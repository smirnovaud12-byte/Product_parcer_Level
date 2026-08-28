import streamlit as st
import pandas as pd
import requests
from bs4 import BeautifulSoup
import re
from urllib.parse import urlparse
import time
from io import BytesIO
import base64
import os
import tempfile
import openpyxl

# Для обработки документов
# pypdf - активно поддерживаемый преемник PyPDF2 (тот же изначальный автор).
# Даём приоритет pypdf: у PyPDF2 есть известная проблема с извлечением текста
# из PDF с определёнными шрифтами/кернингом - между буквами внутри одного
# слова может ошибочно вставляться пробел ("эт ажи" вместо "этажи",
# "плитк ой" вместо "плиткой"). В pypdf этот класс багов исправлен.
# PyPDF2 оставлен как запасной вариант на случай, если pypdf не установлен -
# используется тот же API (PdfReader), так что переключение прозрачно.
# ВАЖНО: запоминаем, какая именно библиотека реально загрузилась - это нужно
# показать в сайдбаре, иначе непонятно, действительно ли используется
# исправленная pypdf или тихо подключился старый PyPDF2 с тем же багом.
PDF_LIBRARY_NAME = None
try:
    import pypdf as PyPDF2
    PDF_LIBRARY_NAME = f'pypdf {getattr(PyPDF2, "__version__", "")}'.strip()
except ImportError:
    try:
        import PyPDF2
        PDF_LIBRARY_NAME = 'PyPDF2 (устаревшая, есть баг с разрывом слов - установите pypdf)'
    except ImportError:
        PyPDF2 = None
        PDF_LIBRARY_NAME = None

try:
    import docx
except ImportError:
    docx = None

try:
    import openpyxl
except ImportError:
    openpyxl = None

# Для рендеринга JS-сайтов (SPA на React/Vue/Next.js и т.п.)
try:
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options as ChromeOptions
    from selenium.webdriver.chrome.service import Service as ChromeService
    from selenium.webdriver.common.by import By
    from selenium.webdriver.common.keys import Keys
    SELENIUM_AVAILABLE = True
except ImportError:
    SELENIUM_AVAILABLE = False

try:
    from webdriver_manager.chrome import ChromeDriverManager
    WEBDRIVER_MANAGER_AVAILABLE = True
except ImportError:
    WEBDRIVER_MANAGER_AVAILABLE = False

# Playwright - альтернатива Selenium для рендеринга JS-сайтов. Используется
# в приоритете, если установлен: умеет намного надёжнее перехватывать
# сетевые (JSON) ответы сайта, чем Selenium через журналы производительности
# браузера, которые на новых версиях Chrome нередко работают нестабильно.
try:
    from playwright.sync_api import sync_playwright
    PLAYWRIGHT_AVAILABLE = True
except ImportError:
    PLAYWRIGHT_AVAILABLE = False

# playwright-stealth - маскирует типичные признаки автоматизации браузера
# (navigator.webdriver=true, отсутствие плагинов, "неправильные" размеры
# экрана и т.п.), по которым защиты вроде Cloudflare/DataDome отличают
# бота от настоящего пользователя. Поддерживаем два варианта установленного
# пакета, т.к. в версии 1.x API называется stealth_sync(page), а в версии
# 2.x его переписали на класс Stealth - используем то, что реально найдётся.
STEALTH_AVAILABLE = False
STEALTH_API = None  # 'legacy' (stealth_sync) или 'class' (Stealth)
try:
    from playwright_stealth import stealth_sync
    STEALTH_AVAILABLE = True
    STEALTH_API = 'legacy'
except ImportError:
    try:
        from playwright_stealth import Stealth
        STEALTH_AVAILABLE = True
        STEALTH_API = 'class'
    except ImportError:
        STEALTH_AVAILABLE = False


# На Streamlit Community Cloud (и вообще на большинстве облачных хостингов)
# сам браузер Chromium не предустановлен - библиотека playwright лишь
# управляет браузером, но не содержит его. Поэтому при первом запуске
# приложения на сервере нужно один раз скачать и установить Chromium.
# @st.cache_resource гарантирует, что установка выполнится один раз за
# всё время жизни контейнера, а не при каждом переисполнении скрипта
# (Streamlit прогоняет файл заново при каждом действии пользователя).
PLAYWRIGHT_BROWSER_READY = False
if PLAYWRIGHT_AVAILABLE:
    import subprocess
    import sys as _sys

    @st.cache_resource(show_spinner="Первый запуск: устанавливаю браузер для рендеринга JS-сайтов (обычно 1-2 минуты)...")
    def _ensure_playwright_chromium():
        try:
            result = subprocess.run(
                [_sys.executable, "-m", "playwright", "install", "chromium"],
                check=True,
                capture_output=True,
                text=True,
                timeout=300,
            )
            return True, result.stdout[-2000:]
        except subprocess.CalledProcessError as e:
            return False, (e.stderr or str(e))[-2000:]
        except Exception as e:
            return False, str(e)

    PLAYWRIGHT_BROWSER_READY, _playwright_install_log = _ensure_playwright_chromium()
    if not PLAYWRIGHT_BROWSER_READY:
        st.sidebar.error(
            "Не удалось установить браузер Chromium для Playwright. "
            "JS-рендеринг сайтов будет недоступен."
        )
        with st.sidebar.expander("Подробности ошибки установки"):
            st.code(_playwright_install_log)

# Виртуальный дисплей (Xvfb) - на облачном сервере нет настоящего монитора,
# поэтому запустить браузер в "видимом" (не headless) режиме напрямую
# нельзя - он просто упадёт с ошибкой "Missing X server". Xvfb эмулирует
# экран в памяти, и браузер думает, что рендерится на настоящий дисплей.
# Это нужно именно для опции "видимый браузер", которая помогает обходить
# антибот-защиты вроде ПИК/Самолёт/Level, детектирующие headless-режим.
VIRTUAL_DISPLAY_READY = False
if PLAYWRIGHT_AVAILABLE and PLAYWRIGHT_BROWSER_READY:
    @st.cache_resource(show_spinner=False)
    def _ensure_virtual_display():
        try:
            from pyvirtualdisplay import Display
            display = Display(visible=0, size=(1920, 1080))
            display.start()
            return True
        except Exception:
            return False

    VIRTUAL_DISPLAY_READY = _ensure_virtual_display()


def apply_stealth(page):
    """
    Применяет stealth-маскировку к странице Playwright, если библиотека
    установлена. Обёрнуто в try/except - если конкретная версия пакета
    поменяла API, парсер должен продолжить работу и без неё, а не упасть.
    """
    if not STEALTH_AVAILABLE:
        return False
    try:
        if STEALTH_API == 'legacy':
            stealth_sync(page)
        else:
            Stealth().apply_stealth_sync(page)
        return True
    except Exception as e:
        _debug_info['stealth_error'] = str(e)
        return False

# Настройка страницы
st.set_page_config(
    page_title="Парсер данных ЖК",
    page_icon="🏗️",
    layout="wide"
)

# Диагностическая информация о последней обработке сайта - сюда попадают
# РЕАЛЬНЫЕ числа (сколько элементов найдено, сколько кликов удалось, сколько
# JSON-ответов поймано), чтобы можно было увидеть, что действительно
# произошло при обработке конкретного сайта, а не гадать по результату.
_debug_info = {}

# Инициализация сессионного состояния для хранения результатов
if 'all_results' not in st.session_state:
    st.session_state.all_results = []

# Заголовок приложения
st.title("Парсер данных по жилым комплексам")
st.markdown("---")

# Ввод названия проекта
st.subheader("Название проекта")

# Инициализация названия проекта в сессии
if 'project_name' not in st.session_state:
    st.session_state.project_name = ""

project_name_input = st.text_input(
    "Введите название проекта (оно будет использовано в названии итогового файла):",
    value=st.session_state.project_name,
    placeholder="Название ЖК"
)

# Сохраняем введенное название в сессию
st.session_state.project_name = project_name_input.strip()

# Если название введено, показываем его
if st.session_state.project_name:
    st.success(f"✅ Текущий проект: **{st.session_state.project_name}**")
else:
    st.warning("⚠️ Введите название проекта перед созданием итогового файла")

st.markdown("---")

# Проверка установленных библиотек
st.sidebar.markdown("### Установленные библиотеки")
if PDF_LIBRARY_NAME and PDF_LIBRARY_NAME.startswith('pypdf'):
    st.sidebar.markdown(f"- PDF-библиотека: ✅ {PDF_LIBRARY_NAME}")
elif PDF_LIBRARY_NAME:
    st.sidebar.markdown(f"- PDF-библиотека: ⚠️ {PDF_LIBRARY_NAME}")
else:
    st.sidebar.markdown("- PDF-библиотека: ❌ не установлена")
st.sidebar.markdown(f"- python-docx: {'✅' if docx else '❌'}")
st.sidebar.markdown(f"- openpyxl: {'✅' if openpyxl else '❌'}")

st.sidebar.markdown(f"- Selenium (JS-рендеринг): {'✅' if SELENIUM_AVAILABLE else '❌'}")
if PLAYWRIGHT_AVAILABLE and PLAYWRIGHT_BROWSER_READY:
    _playwright_status = "✅"
elif PLAYWRIGHT_AVAILABLE:
    _playwright_status = "⚠️ библиотека есть, браузер не установился"
else:
    _playwright_status = "❌"
st.sidebar.markdown(f"- Playwright (JS-рендеринг, рекомендуется): {_playwright_status}")
st.sidebar.markdown(f"- playwright-stealth (маскировка от анти-бот защиты): {'✅' if STEALTH_AVAILABLE else '❌'}")

if not PyPDF2:
    st.sidebar.warning("Для работы с PDF установите: pip install pypdf")
elif PDF_LIBRARY_NAME and not PDF_LIBRARY_NAME.startswith('pypdf'):
    st.sidebar.warning(
        "У вас установлен старый PyPDF2 - он ломает слова при извлечении "
        "текста из PDF. Замените командой: pip uninstall PyPDF2 && pip install pypdf"
    )
if not docx:
    st.sidebar.warning("Для работы с DOCX установите: pip install python-docx")
if not SELENIUM_AVAILABLE:
    st.sidebar.warning(
        "Для парсинга JS-сайтов (React/Vue/Next.js) установите: "
        "pip install selenium webdriver-manager"
    )
if not PLAYWRIGHT_AVAILABLE:
    st.sidebar.warning(
        "Для более надёжного сбора данных со сложных JS-сайтов установите Playwright "
        "(выполните по очереди 2 команды в терминале): "
        "1) pip install playwright   2) playwright install chromium"
    )
if PLAYWRIGHT_AVAILABLE and not STEALTH_AVAILABLE:
    st.sidebar.warning(
        "Для обхода анти-бот защиты (ПИК, Самолет, ФСК и т.п.) установите "
        "playwright-stealth: pip install playwright-stealth"
    )

# Настройка режима парсинга сайтов
st.sidebar.markdown("### Режим парсинга сайтов")
_any_js_engine = SELENIUM_AVAILABLE or (PLAYWRIGHT_AVAILABLE and PLAYWRIGHT_BROWSER_READY)
force_js_rendering = st.sidebar.checkbox(
    "Всегда рендерить через браузер (медленнее, но надёжнее для SPA-сайтов)",
    value=False,
    disabled=not _any_js_engine,
    help="Включите, если знаете, что сайт построен на React/Vue/Next.js "
         "и обычный запрос не отдаёт нужный текст."
)
expand_detail_popups_enabled = st.sidebar.checkbox(
    "Кликать по \"Подробнее\"/\"Узнать больше\" (доставать текст из всплывающих окон)",
    value=True,
    disabled=not _any_js_engine,
    help="На части сайтов полное описание показывается только во всплывающем "
         "окне после клика по кнопке. Работает только вместе с рендерингом "
         "через браузер и немного увеличивает время обработки одного сайта."
)
debug_mode_enabled = st.sidebar.checkbox(
    "Режим диагностики (показывать реальные числа по каждому сайту)",
    value=False,
    help="Показывает, сколько кликабельных элементов найдено, сколько кликов "
         "сработало, сколько JSON-ответов сервера поймано, и даёт скачать "
         "«сырой» текст, который парсер реально получил с сайта - без этого "
         "невозможно понять, ЧТО именно не сработало на конкретном сайте."
)
visible_browser_enabled = st.sidebar.checkbox(
    "Запускать браузер в ВИДИМОМ режиме (для защищённых сайтов вроде ПИК, Level, Самолет)",
    value=False,
    disabled=not (PLAYWRIGHT_AVAILABLE and PLAYWRIGHT_BROWSER_READY and VIRTUAL_DISPLAY_READY),
    help="Часть анти-бот защит детектирует именно 'headless' (безголовый, "
         "без окна) режим браузера и блокирует такие запросы, даже если "
         "остальное выглядит как обычный пользователь. В видимом режиме "
         "Playwright открывает настоящее окно Chrome на экране - это почти "
         "неотличимо от того, как если бы вы сами зашли на сайт вручную. "
         "Минусы: работает только на компьютере с экраном (не в облаке/на "
         "сервере без графической оболочки), окно будет видно на экране во "
         "время обработки, и обработка идёт чуть медленнее."
)

def clean_sentence(sentence):
    """
    Очищает предложение от лишних пробелов и технических символов
    """
    if not sentence:
        return ""
    
    # Удаляем множественные пробелы
    sentence = re.sub(r'\s+', ' ', sentence).strip()
    
    # Удаляем лишние знаки препинания в конце
    sentence = re.sub(r'[.!?,;:]{2,}$', '.', sentence)
    
    # Удаляем технические маркеры
    sentence = re.sub(r'\[{"[^"]+"[^\]]+\}\]', '', sentence)
    sentence = re.sub(r'{"[^"]+"[^"]*"}', '', sentence)
    sentence = re.sub(r'"lid":"[^"]+"', '', sentence)
    sentence = re.sub(r'"ls":"[^"]+"', '', sentence)
    sentence = re.sub(r'"li_[^"]+":"[^"]+"', '', sentence)

    # Удаляем "обрывки" HTML-тегов без открывающей "<" (например "li>", "ul>",
    # "strong>", "br >") - иногда попадают в текст, если у сайта в разметке
    # или в подгруженном описании встречается неэкранированный фрагмент HTML
    sentence = re.sub(
        r'\b(li|ul|ol|p|div|span|strong|em|br|sup|sub|b|i)\s*>',
        '', sentence, flags=re.IGNORECASE
    )

    # Удаляем куски похожие на JS/шаблонный код (стрелочные функции,
    # шаблонные строки, JSON-подобные конструкции), которые иногда
    # просачиваются в текст со страниц на React/Vue и похожих технологиях
    sentence = re.sub(r'`[^`]*`', '', sentence)
    sentence = re.sub(r'\$\{[^}]*\}', '', sentence)
    sentence = re.sub(r'\(\s*[a-zA-Z]\s*,\s*[a-zA-Z]\s*\)\s*=>', '', sentence)
    
    # Удаляем "буквальные" escape-последовательности вида \r \n \t (это два
    # символа - обратный слэш и буква, а не настоящий перевод строки), которые
    # иногда просачиваются из технических источников
    sentence = re.sub(r'\\[rnt]', ' ', sentence)

    # Удаляем URL-кодировки
    sentence = re.sub(r'\\u[0-9a-fA-F]{4}', '', sentence)
    sentence = re.sub(r'%[0-9a-fA-F]{2}', '', sentence)
    
    # Очищаем от лишних пробелов после удаления
    sentence = re.sub(r'\s+', ' ', sentence).strip()

    # Если после очистки в предложении осталось много "технических" символов
    # (фигурные/квадратные скобки, обратные слэши и т.п.) относительно длины -
    # это, скорее всего, обрывок кода, а не настоящий текст, и его лучше
    # отбросить целиком, чем показывать пользователю в итоговой таблице
    if sentence:
        tech_chars = len(re.findall(r'[{}\[\]\\`]|=>', sentence))
        if tech_chars >= 2 and tech_chars > len(sentence) / 20:
            return ""
    
    return sentence

# ============================================================================
# ПРОВЕРКА КЛЮЧЕВОГО СЛОВА КАК ЦЕЛОГО СЛОВА/ФРАЗЫ (а не как случайной подстроки)
# ============================================================================
# Раньше проверка вида `keyword.lower() in text.lower()` считала совпадением
# любое вхождение подстроки - например, ключевое слово "меди" (медь, для
# проводки) находило "медИЦИНСКОГО" (медицинский кластер), а "обой" (обои)
# находило "с-ОБОЙ" (застройщик оставляет за СОБОЙ право). Из-за этого текст
# на совершенно другую тему попадал не в то поле таблицы.
# Эта функция считает совпадением только целое слово/фразу, а не любую
# подстроку внутри более длинного слова.

_KEYWORD_PATTERN_CACHE = {}

def _keyword_pattern(keyword):
    pattern = _KEYWORD_PATTERN_CACHE.get(keyword)
    if pattern is None:
        escaped = re.escape(keyword.lower().strip())
        # ВАЖНО: проверяем границу слова только СЛЕВА от keyword, а не с обеих
        # сторон. Подавляющее большинство ключевых слов в этом файле - это
        # сознательно взятые ОСНОВЫ слов (например 'отделк', 'потолк', 'фасад'
        # как стем для 'фасада'/'фасадов', 'парков' для 'парковка'/'парковки'),
        # а не целые слова - расчёт на то, что они совпадут с ЛЮБЫМ падежом/
        # окончанием. Если требовать отсутствие буквы ещё и СПРАВА, такая
        # основа в принципе не может совпасть ни с одним склонением слова
        # (после 'отделк' почти всегда идёт буква - 'а', 'и', 'у' и т.п.),
        # и вся эта система стемминга по всему файлу молча не работает.
        # Проверка слева всё ещё нужна - без неё keyword мог бы случайно
        # "найтись" как кусок середины совсем другого слова.
        pattern = re.compile(r'(?<![а-яёa-z0-9])' + escaped)
        _KEYWORD_PATTERN_CACHE[keyword] = pattern
    return pattern


def keyword_in_text(keyword, text_lower):
    """
    Проверяет, встречается ли keyword в text_lower как отдельное слово/фраза,
    а не как часть другого, более длинного слова.
    Ожидает, что text_lower уже приведён к нижнему регистру.
    """
    if not keyword or not text_lower:
        return False
    return _keyword_pattern(keyword).search(text_lower) is not None


def find_keyword_in_text(keyword, text_lower):
    """
    Как keyword_in_text, но возвращает позицию (start) найденного целого
    слова/фразы в тексте, или -1, если не найдено. Используется там, где
    раньше был text.lower().find(keyword.lower()).
    """
    if not keyword or not text_lower:
        return -1
    match = _keyword_pattern(keyword).search(text_lower)
    return match.start() if match else -1

# Функция для извлечения всех предложений, содержащих нужные данные
def extract_sentences_with_keywords(text, keywords, max_sentences=12):
    """
    Ищет предложения, содержащие ключевые слова, и возвращает их
    """
    if not text:
        return ""

    sentences = re.split(r'[.!?]+', text)
    found_sentences = []
    seen_normalized = set()  # нормализованные версии для честного сравнения дублей

    for sentence in sentences:
        sentence = sentence.strip()
        if not sentence:
            continue

        sentence_lower = sentence.lower()
        for keyword in keywords:
            if keyword_in_text(keyword, sentence_lower):
                clean_sent = clean_sentence(' '.join(sentence.split()))
                # Сравниваем без учёта регистра и краевой пунктуации/пробелов,
                # чтобы отловить дубли вида "Текст." и "текст" как один и тот же
                normalized = re.sub(r'\s+', ' ', clean_sent.lower()).strip('.,;:!? ')
                if clean_sent and normalized and normalized not in seen_normalized:
                    found_sentences.append(clean_sent)
                    seen_normalized.add(normalized)
                break

    if found_sentences:
        return '. '.join(found_sentences[:max_sentences]) + '.'

    return ""

# ============================================================================
# УНИФИЦИРОВАННАЯ ФУНКЦИЯ ДЛЯ ПОСТ-ОБРАБОТКИ ТЕКСТА
# ============================================================================

def post_process_text(text: str, keywords: list, max_sentences: int = 15) -> str:
    """
    Унифицированная функция для пост-обработки текста.
    Разделяет склеенные предложения и повторно прогоняет через ключевые слова.
    
    Параметры:
        text: текст для обработки
        keywords: список ключевых слов для данного поля
        max_sentences: максимальное количество предложений в результате
    
    Возвращает:
        очищенный структурированный текст
    """
    if not text or not isinstance(text, str):
        return ""
    
    # Шаг 1: Разделяем склеенные предложения.
    # Эвристика "строчная буква + пробел + заглавная буква" применяется
    # ТОЛЬКО как страховка для текста, где пунктуации почти нет (то есть
    # источник реально не расставил границы предложений). Если в тексте
    # и так достаточно точек/! /? (например, после фикса извлечения из HTML,
    # который расставляет реальные точки на границах блоков), эту эвристику
    # включать не нужно - она ошибочно режет фразы
    punctuation_count = len(re.findall(r'[.!?]', text))
    words_count = max(len(text.split()), 1)
    is_underpunctuated = (punctuation_count / words_count) < 0.02

    if is_underpunctuated:
        text = re.sub(r'([а-яa-z])\s+([А-ЯA-Z])', r'\1. \2', text)

    # Добавляем пробелы после .!? если их нет
    text = re.sub(r'([.!?])([А-ЯA-Z])', r'\1. \2', text)
    text = re.sub(r'([.!?])([а-яa-z])', r'\1. \2', text)
    # Убираем лишние точки
    text = re.sub(r'\.\.+', '.', text)
    text = re.sub(r'\s+', ' ', text).strip()
    
    # Шаг 2: Повторно прогоняем через extract_sentences_with_keywords
    if keywords:
        result = extract_sentences_with_keywords(text, keywords, max_sentences)
        if result:
            return result
    
    return text

# Функция для получения "сырого" HTML обычным запросом (быстро, но не видит JS)
def get_website_text_requests(url):
    try:
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
            'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8',
            'Accept-Language': 'ru-RU,ru;q=0.9,en-US;q=0.8,en;q=0.7'
        }
        
        response = requests.get(url, headers=headers, timeout=20, allow_redirects=True)
        response.raise_for_status()
        response.encoding = response.apparent_encoding or 'utf-8'
        
        return response.text
        
    except requests.exceptions.RequestException as e:
        st.warning(f"⚠️ Ошибка при загрузке {url}: {str(e)}")
        return None


# Функция для прокрутки ГОРИЗОНТАЛЬНЫХ каруселей/слайдеров (Selenium).
# Наша обычная прокрутка идёт только вниз по странице - но некоторые блоки
# (например, карточки "Типы планировок", фотогалереи) прокручиваются не вниз,
# а вбок, и часть карточек не отрисовывается, пока их не "проскроллить" по
# горизонтали - точно так же, как с вертикальной "ленивой" загрузкой.
def _scroll_horizontal_carousels(driver, max_containers=20, steps=6):
    js_find = """
    var all = document.querySelectorAll('body *');
    var result = [];
    for (var i = 0; i < all.length; i++) {
        var el = all[i];
        if (el.scrollWidth > el.clientWidth + 40 && el.clientWidth > 150) {
            result.push(el);
        }
    }
    result.forEach(function (el, idx) { el.setAttribute('data-__hscroll_target__', String(idx)); });
    return result.length;
    """
    try:
        count = driver.execute_script(js_find) or 0
    except Exception:
        return

    for idx in range(min(count, max_containers)):
        try:
            el = driver.find_element(By.CSS_SELECTOR, f'[data-__hscroll_target__="{idx}"]')
            max_scroll = driver.execute_script(
                "return arguments[0].scrollWidth - arguments[0].clientWidth;", el
            )
            if not max_scroll or max_scroll <= 0:
                continue
            for step in range(1, steps + 1):
                pos = int(max_scroll * step / steps)
                driver.execute_script("arguments[0].scrollLeft = arguments[1];", el, pos)
                time.sleep(0.4)
        except Exception:
            continue


# Функция для поиска ВСЕХ кликабельных элементов-триггеров ("Подробнее" и т.п.)
# на странице - не только <button>/<a>/элементов с классом "btn".
# Раньше поиск ограничивался XPath-запросом по конкретным тегам и классам,
# из-за чего пропускались сайты, где такие кнопки сделаны из обычных <div>
# или <span> с собственными (непредсказуемыми) CSS-классами разработчика -
# например, level.ru и похожие сайты на React/Next.js.
# Эта функция ищет ЛЮБОЙ элемент на странице с коротким текстом, совпадающим
# с одним из "слов-триггеров", независимо от тега и класса.
def _find_clickable_trigger_elements(driver, trigger_words, max_text_len=60):
    """
    Возвращает список найденных на странице элементов-триггеров: как кнопок
    "Подробнее"/"Узнать больше" (по совпадению текста), так и переключателей
    вкладок/табов (по стандартным для вкладок HTML-атрибутам вроде role="tab"
    или aria-selected) - на многих сайтах доп. текст (например, про разные
    варианты отделки) открывается именно переключением вкладки, а не кнопкой
    с подписью "Подробнее". Если один найденный элемент вложен в другой
    найденный элемент, в результат попадает только самый "внутренний" -
    чтобы не кликать дважды по одному и тому же месту.
    """
    js = """
    var triggers = arguments[0];
    var maxLen = arguments[1];
    var all = document.querySelectorAll('body *');
    var found = [];
    for (var i = 0; i < all.length; i++) {
        var el = all[i];
        var tag = el.tagName ? el.tagName.toLowerCase() : '';
        if (tag === 'script' || tag === 'style' || tag === 'noscript') continue;
        var text = (el.innerText || el.textContent || '').replace(/\\s+/g, ' ').trim();
        if (!text || text.length > maxLen) continue;
        var low = text.toLowerCase();
        var isTrigger = false;
        for (var j = 0; j < triggers.length; j++) {
            if (low.indexOf(triggers[j]) !== -1) {
                isTrigger = true;
                break;
            }
        }
        // Переключатели вкладок (табов) - стандартные ARIA-атрибуты,
        // не зависят от конкретных слов и работают на любых похожих сайтах
        if (!isTrigger) {
            var ariaSelected = el.getAttribute && el.getAttribute('aria-selected');
            var role = el.getAttribute && el.getAttribute('role');
            var hasDataTab = el.hasAttribute && (el.hasAttribute('data-tab') || el.hasAttribute('data-tab-target'));
            if (ariaSelected === 'false' || role === 'tab' || hasDataTab) {
                isTrigger = true;
            }
        }
        if (isTrigger) {
            found.push(el);
        }
    }
    var leaves = found.filter(function (el) {
        return !found.some(function (other) {
            return other !== el && el.contains(other);
        });
    });
    return leaves;
    """
    try:
        elements = driver.execute_script(js, trigger_words, max_text_len)
        return elements or []
    except Exception:
        return []


# Функция для получения HTML через headless-браузер (видит контент, отрисованный JS)
def _expand_detail_popups(driver, max_clicks=40, wait_after_click=1.0):
    """
    Кликает по кнопкам-триггерам всплывающих окон с доп. описанием
    ("Подробнее", "Узнать больше" и т.п.) - на многих сайтах полный текст
    появляется в DOM только после такого клика, а не сразу при загрузке
    страницы или при прокрутке.

    Возвращает список HTML-снимков страницы сразу после каждого удачного
    клика (в них должен содержаться текст открывшегося окна).
    """
    trigger_words = [
        'подробнее', 'узнать больше', 'смотреть', 'читать далее',
        'показать', 'развернуть', 'детальнее', 'что входит', 'подробно',
        'посмотреть', 'раскрыть', 'открыть'
    ]
    html_snapshots = []

    original_url = driver.current_url

    candidates = _find_clickable_trigger_elements(driver, trigger_words)

    clicked = 0
    for el in candidates:
        if clicked >= max_clicks:
            break
        try:
            if not el.is_displayed():
                continue

            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", el)
            time.sleep(0.15)
            driver.execute_script("arguments[0].click();", el)

            # Ждём несколько секунд - на некоторых сайтах текст в открывшемся
            # окне/вкладке подгружается не мгновенно, а отдельным запросом
            # к серверу (может занять 1-3 сек).
            time.sleep(max(wait_after_click, 2.0))

            # Если клик увёл на другую страницу вместо открытия окна - возвращаемся
            if driver.current_url != original_url:
                driver.get(original_url)
                time.sleep(1.5)
                continue

            # Сохраняем снимок страницы после КАЖДОГО клика, а не только когда
            # страница выросла в размере - переключение вкладки может ЗАМЕНИТЬ
            # текст на экране, а не добавить к нему, и старая проверка на рост
            # размера такие случаи пропускала (в частности - варианты отделки).
            after_html = driver.page_source
            html_snapshots.append(after_html)

            # Пытаемся закрыть всплывающее окно, чтобы оно не мешало следующим кликам
            try:
                driver.find_element(By.TAG_NAME, 'body').send_keys(Keys.ESCAPE)
            except Exception:
                pass
            try:
                close_candidates = driver.find_elements(
                    By.XPATH,
                    "//button[contains(@class,'close')] | //button[contains(@aria-label,'Закрыть')] "
                    "| //*[contains(@class,'modal-close')] | //*[contains(@class,'popup-close')]"
                )
                for cb in close_candidates:
                    if cb.is_displayed():
                        driver.execute_script("arguments[0].click();", cb)
                        break
            except Exception:
                pass

            time.sleep(0.3)
            clicked += 1
        except Exception:
            continue

    _debug_info['selenium_candidates_found'] = len(candidates)
    _debug_info['selenium_clicks_successful'] = clicked
    return html_snapshots


# ============================================================================
# "ПОДСЛУШИВАНИЕ" СЕТЕВЫХ ЗАПРОСОВ САЙТА (аккуратная версия)
# ============================================================================
# На части сайтов нужный текст (например, про разные варианты отделки)
# не появляется в коде страницы даже после клика по кнопке/вкладке - сайт
# получает его отдельным запросом к своему серверу в формате JSON и рисует
# на экране программно, но не всегда так, чтобы это можно было поймать через
# клики и ожидание.
#
# Первая версия этого механизма пыталась искать текст в ЛЮБОМ сетевом ответе
# через регулярные выражения "найди всё в кавычках" - из-за этого в текст
# попадали и файлы с программным кодом сайта (JS-файлы тоже помечены как
# "текстовые" ответы). Эта версия работает строже: обрабатывает ТОЛЬКО
# ответы с типом "json" и распознаёт их как настоящую структуру данных
# (через json.loads). Программный код (JS) не является правильным JSON и
# просто не пройдёт эту проверку - он автоматически отсеивается сам по себе,
# без необходимости угадывать его признаки вручную.

def _walk_json_for_text(node, out, min_len=15, max_len=3000, depth=0):
    """
    Рекурсивно обходит разобранный JSON-ответ и собирает строковые значения,
    похожие на настоящий читаемый текст на русском языке (а не на технические
    поля вроде id, ссылок, координат, цветов и т.п.). Если значение похоже на
    HTML-разметку (частая ситуация для "форматированного" описания, которое
    сайт хранит как строку с тегами) - теги аккуратно вычищаются через
    BeautifulSoup, чтобы в тексте не оставалось обрывков вида "li>", "p>".
    """
    if depth > 12:
        return

    skip_keys = {
        'id', 'uuid', 'slug', 'url', 'href', 'src', 'link',
        'color', 'hex', 'icon', 'image', 'img', 'photo',
        'lat', 'lng', 'latitude', 'longitude', 'code', 'type',
        'className', 'class', 'key', 'token', 'hash'
    }

    if isinstance(node, dict):
        for key, value in node.items():
            if isinstance(key, str) and key.lower() in skip_keys:
                continue
            _walk_json_for_text(value, out, min_len, max_len, depth + 1)
    elif isinstance(node, list):
        for item in node:
            _walk_json_for_text(item, out, min_len, max_len, depth + 1)
    elif isinstance(node, str):
        text = node.strip()
        if len(text) < min_len or len(text) > max_len:
            return
        if not re.search(r'[а-яёА-ЯЁ]', text):
            return
        if text.startswith('http') or '://' in text:
            return
        # Похоже на программный код/шаблон - пропускаем
        if re.search(r'=>|function\s*\(|\$\{|^\s*var\s|^\s*const\s', text):
            return
        # Если значение содержит HTML-разметку - извлекаем только сам текст
        if '<' in text and '>' in text:
            try:
                text = BeautifulSoup(text, 'html.parser').get_text(' ', strip=True)
            except Exception:
                pass
        text = re.sub(r'\s+', ' ', text).strip()
        if text and len(text) >= min_len:
            out.append(text)


def _collect_network_json_texts(driver, min_body_len=40):
    """
    Забирает тексты из ВСЕХ JSON-ответов, которые сервер сайта прислал
    браузеру за время работы со страницей (нужно заранее включить
    Network-логирование - см. get_website_text_rendered). Ответы, которые
    не разбираются как правильный JSON (например, файлы с кодом), пропускаются.
    """
    import json as _json

    texts = []
    total_log_entries = 0
    json_mime_responses = 0
    parsed_json_responses = 0

    try:
        logs = driver.get_log('performance')
    except Exception as e:
        _debug_info['selenium_performance_log_error'] = str(e)
        _debug_info['selenium_network_json_responses_parsed'] = 0
        _debug_info['selenium_network_texts_found'] = 0
        return texts

    total_log_entries = len(logs)
    seen_ids = set()
    skip_extensions = ('.js', '.css', '.map', '.svg', '.png', '.jpg', '.jpeg',
                        '.woff', '.woff2', '.gif', '.webp', '.ico')

    for entry in logs:
        try:
            message = _json.loads(entry['message'])['message']
            if message.get('method') != 'Network.responseReceived':
                continue
            params = message.get('params', {})
            response = params.get('response', {})
            mime = (response.get('mimeType') or '').lower()
            resp_url = (response.get('url') or '').lower()

            # Строго только JSON - никаких файлов с кодом/стилями/картинками,
            # даже если в их mime-типе тоже случайно встречается слово "text"
            if 'json' not in mime:
                continue
            if resp_url.split('?')[0].endswith(skip_extensions):
                continue
            json_mime_responses += 1

            request_id = params.get('requestId')
            if not request_id or request_id in seen_ids:
                continue
            seen_ids.add(request_id)

            body_result = driver.execute_cdp_cmd('Network.getResponseBody', {'requestId': request_id})
            body = body_result.get('body', '') if body_result else ''
            if not body or len(body) < min_body_len:
                continue

            # Проверяем, что это ДЕЙСТВИТЕЛЬНО правильный JSON, а не что-то
            # другое, помеченное сайтом как json по ошибке - код (JS) сюда
            # не пройдёт и будет автоматически пропущен.
            try:
                data = _json.loads(body)
            except Exception:
                continue

            parsed_json_responses += 1
            _walk_json_for_text(data, texts)
        except Exception:
            continue

    _debug_info['selenium_performance_log_entries'] = total_log_entries
    _debug_info['selenium_network_json_mime_responses'] = json_mime_responses
    _debug_info['selenium_network_json_responses_parsed'] = parsed_json_responses
    _debug_info['selenium_network_texts_found'] = len(texts)
    return texts


def get_website_text_rendered(url, wait_seconds=8, expand_popups=True, visible_browser=False):
    """
    Открывает страницу в headless Chrome через Selenium, дожидается выполнения JS
    (React/Vue/Next.js и т.п.) и возвращает итоговый HTML DOM (driver.page_source).
    Нужен для сайтов, где часть контента подгружается/рендерится скриптами
    и отсутствует в исходном ответе сервера.

    Если expand_popups=True, дополнительно кликает по кнопкам вида "Подробнее"/
    "Узнать больше" и по вкладкам/переключателям (табам), чтобы вытащить текст,
    который показывается только после клика (а не сразу в HTML). Плюс отдельно
    забирает текст из JSON-ответов сервера сайта - на случай, если нужный текст
    приходит с сервера, но сайт не успевает (или не показывает его вовсе)
    отрисовать на экране.
    """
    if not SELENIUM_AVAILABLE:
        return None

    options = ChromeOptions()
    if not visible_browser:
        options.add_argument('--headless=new')
    options.add_argument('--no-sandbox')
    options.add_argument('--disable-dev-shm-usage')
    options.add_argument('--disable-gpu')
    options.add_argument('--window-size=1920,1080')
    options.add_argument(
        'user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 '
        '(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
    )
    # Включаем сбор журнала сетевых запросов - без этого get_log('performance')
    # ничего не вернёт и забрать тексты из JSON-ответов не получится.
    try:
        options.set_capability('goog:loggingPrefs', {'performance': 'ALL'})
    except Exception:
        pass

    driver = None
    try:
        if WEBDRIVER_MANAGER_AVAILABLE:
            service = ChromeService(ChromeDriverManager().install())
            driver = webdriver.Chrome(service=service, options=options)
        else:
            # Если chromedriver уже стоит в PATH - webdriver-manager не обязателен
            driver = webdriver.Chrome(options=options)

        # Включаем сетевой домен CDP до навигации, чтобы можно было получать
        # тела JSON-ответов через Network.getResponseBody.
        network_enabled = False
        try:
            driver.execute_cdp_cmd('Network.enable', {})
            network_enabled = True
        except Exception:
            network_enabled = False

        driver.set_page_load_timeout(30)
        driver.get(url)
        time.sleep(wait_seconds)  # ждём первичный рендер JS

        # Прокручиваем страницу ПОСТЕПЕННО, шаг за шагом (как реальный
        # пользователь), а не прыжком сразу в конец. Многие сайты не просто
        # прячут контент за CSS, а вообще не добавляют раздел в код страницы,
        # пока он не попадёт в видимую область экрана ("ленивая загрузка
        # по прокрутке") - при прыжке сразу в конец такие разделы просто
        # "перепрыгиваются" и никогда не подгружаются.
        viewport_height = driver.execute_script("return window.innerHeight") or 900
        current_position = 0
        stable_count = 0
        for _ in range(60):  # предохранитель от бесконечного цикла на очень длинных страницах
            current_position += int(viewport_height * 0.8)  # с небольшим нахлёстом
            driver.execute_script(f"window.scrollTo(0, {current_position});")
            time.sleep(0.5)

            page_height = driver.execute_script("return document.body.scrollHeight")
            if current_position >= page_height:
                stable_count += 1
                if stable_count >= 2:
                    break
            else:
                stable_count = 0

        # Возвращаемся наверх - некоторые сайты дорисовывают "верхние" блоки
        # только при возврате к началу страницы после прокрутки
        driver.execute_script("window.scrollTo(0, 0);")
        time.sleep(0.5)

        # Прокручиваем горизонтальные карусели/слайдеры (например, "Типы
        # планировок") - контент внутри них может не дорисовываться, пока
        # карточка не "проскроллена" в видимую область по горизонтали.
        _scroll_horizontal_carousels(driver)

        popup_html_snapshots = []
        if expand_popups:
            popup_html_snapshots = _expand_detail_popups(driver)

        html = driver.page_source

        # Если что-то нашли во всплывающих окнах/вкладках - добавляем этот текст
        # отдельным блоком в конец HTML, чтобы он тоже прошёл через общую
        # очистку/поиск по ключевым словам вместе с основным содержимым
        if popup_html_snapshots:
            extra_texts = []
            for snapshot in popup_html_snapshots:
                extracted = extract_text_from_html(snapshot)
                if extracted:
                    extra_texts.append(extracted)
            if extra_texts:
                combined = ' '.join(extra_texts)
                injection = f'<div id="__expanded_popups__">{combined}</div>'
                if '</body>' in html:
                    html = html.replace('</body>', injection + '</body>')
                else:
                    html = html + injection

        # Тексты, забранные напрямую из JSON-ответов сервера сайта
        if network_enabled:
            network_texts = _collect_network_json_texts(driver)
            if network_texts:
                seen = set()
                unique_texts = []
                for t in network_texts:
                    if t not in seen:
                        seen.add(t)
                        unique_texts.append(t)
                combined_network = '. '.join(unique_texts)
                injection = f'<div id="__network_data__">{combined_network}</div>'
                if '</body>' in html:
                    html = html.replace('</body>', injection + '</body>')
                else:
                    html = html + injection

        _debug_info['engine'] = 'selenium'
        _debug_info['final_html_len'] = len(html) if html else 0

        return html
    except Exception as e:
        _debug_info['engine'] = 'selenium'
        _debug_info['fatal_error'] = str(e)
        st.warning(f"⚠️ Ошибка при Selenium-рендеринге {url}: {str(e)}")
        return None
    finally:
        if driver:
            driver.quit()


def _expand_detail_popups_playwright(page, max_clicks=40, wait_after_click=2.0):
    """
    Playwright-версия _expand_detail_popups: кликает по кнопкам-триггерам
    ("Подробнее", "Узнать больше") и по переключателям вкладок (табам),
    используя ту же логику поиска, что и в Selenium-версии.
    """
    trigger_words = [
        'подробнее', 'узнать больше', 'смотреть', 'читать далее',
        'показать', 'развернуть', 'детальнее', 'что входит', 'подробно',
        'посмотреть', 'раскрыть', 'открыть'
    ]
    html_snapshots = []
    original_url = page.url

    js = """
    (args) => {
        var triggers = args[0];
        var maxLen = args[1];
        var all = document.querySelectorAll('body *');
        var found = [];
        for (var i = 0; i < all.length; i++) {
            var el = all[i];
            var tag = el.tagName ? el.tagName.toLowerCase() : '';
            if (tag === 'script' || tag === 'style' || tag === 'noscript') continue;
            var text = (el.innerText || el.textContent || '').replace(/\\s+/g, ' ').trim();
            if (!text || text.length > maxLen) continue;
            var low = text.toLowerCase();
            var isTrigger = false;
            for (var j = 0; j < triggers.length; j++) {
                if (low.indexOf(triggers[j]) !== -1) { isTrigger = true; break; }
            }
            if (!isTrigger) {
                var ariaSelected = el.getAttribute && el.getAttribute('aria-selected');
                var role = el.getAttribute && el.getAttribute('role');
                var hasDataTab = el.hasAttribute && (el.hasAttribute('data-tab') || el.hasAttribute('data-tab-target'));
                if (ariaSelected === 'false' || role === 'tab' || hasDataTab) isTrigger = true;
            }
            if (isTrigger) found.push(el);
        }
        var leaves = found.filter(function (el) {
            return !found.some(function (other) { return other !== el && el.contains(other); });
        });
        leaves.forEach(function (el, idx) { el.setAttribute('data-__click_target__', String(idx)); });
        return leaves.length;
    }
    """
    try:
        count = page.evaluate(js, [trigger_words, 60])
    except Exception:
        count = 0

    clicked = 0
    for idx in range(count or 0):
        if clicked >= max_clicks:
            break
        try:
            el = page.query_selector(f'[data-__click_target__="{idx}"]')
            if not el or not el.is_visible():
                continue

            el.scroll_into_view_if_needed()
            time.sleep(0.15)
            # force=True - кликаем, даже если Playwright считает, что элемент
            # чем-то перекрыт (например, не до конца закрывшимся предыдущим
            # окном). Без force=True один незакрывшийся попап мог заблокировать
            # ВСЕ последующие клики подряд - именно так Selenium кликает через
            # JS всегда (без проверки перекрытия), а здесь это нужно указать явно.
            try:
                el.click(timeout=3000, force=True)
            except Exception:
                # Запасной вариант - клик напрямую через JS в браузере,
                # полностью в обход проверок Playwright (как делает Selenium)
                el.evaluate("el => el.click()")
            time.sleep(max(wait_after_click, 2.0))

            if page.url != original_url:
                page.goto(original_url)
                time.sleep(1.5)
                continue

            html_snapshots.append(page.content())

            # Пытаемся закрыть всплывающее окно, чтобы оно не мешало следующим кликам
            try:
                page.keyboard.press('Escape')
            except Exception:
                pass
            try:
                close_el = page.query_selector(
                    "button[class*='close'], button[aria-label*='Закрыть'], "
                    "[class*='modal-close'], [class*='popup-close']"
                )
                if close_el and close_el.is_visible():
                    close_el.click(timeout=1000, force=True)
            except Exception:
                pass

            time.sleep(0.3)
            clicked += 1
        except Exception:
            continue

    _debug_info['playwright_candidates_found'] = count or 0
    _debug_info['playwright_clicks_successful'] = clicked
    return html_snapshots


def get_website_text_playwright(url, wait_seconds=8, expand_popups=True, visible_browser=False):
    """
    Альтернатива get_website_text_rendered() на основе Playwright вместо
    Selenium. Используется в приоритете, если Playwright установлен -
    он умеет по-настоящему надёжно перехватывать JSON-ответы сайта через
    официальное событие "response", в отличие от Selenium, которому для
    этого приходится полагаться на журналы производительности браузера
    (goog:loggingPrefs), которые на новых версиях Chrome часто работают
    нестабильно и могут молча ничего не возвращать.
    """
    if not PLAYWRIGHT_AVAILABLE or not PLAYWRIGHT_BROWSER_READY:
        return None

    network_texts = []
    network_json_responses_seen = [0]  # список из 1 элемента - чтобы менять значение из вложенной функции
    network_json_responses_parsed = [0]
    skip_extensions = ('.js', '.css', '.map', '.svg', '.png', '.jpg', '.jpeg',
                        '.woff', '.woff2', '.gif', '.webp', '.ico')

    # Здесь запоминаем сами адреса JSON API-эндпоинтов, которые сайт дёргает
    # для подгрузки данных - это то, что нужно, чтобы в будущем обращаться
    # к ним НАПРЯМУЮ через requests, вообще без браузера. Ключ - URL без
    # query-параметров (чтобы одинаковые по сути запросы с разными
    # параметрами не плодили десятки "разных" эндпоинтов в списке).
    network_json_endpoints = {}

    def handle_response(response):
        try:
            content_type = (response.headers.get('content-type') or '').lower()
            if 'json' not in content_type:
                return
            resp_url_no_qs = response.url.split('?')[0]
            resp_url_lower = resp_url_no_qs.lower()
            if resp_url_lower.endswith(skip_extensions):
                return
            network_json_responses_seen[0] += 1
            data = response.json()
            network_json_responses_parsed[0] += 1
            _walk_json_for_text(data, network_texts)

            # Запоминаем эндпоинт: метод, статус, полный URL (с параметрами -
            # он может понадобиться таким, какой есть, для прямого запроса),
            # и структуру верхнего уровня ответа, чтобы можно было быстро
            # понять, что это за данные, не открывая весь JSON целиком.
            if resp_url_no_qs not in network_json_endpoints:
                try:
                    req = response.request
                    if isinstance(data, dict):
                        shape = f"объект, ключи: {list(data.keys())[:15]}"
                    elif isinstance(data, list):
                        shape = f"массив из {len(data)} элементов"
                    else:
                        shape = str(type(data).__name__)
                    network_json_endpoints[resp_url_no_qs] = {
                        'url': response.url,
                        'method': req.method if req else '?',
                        'status': response.status,
                        'shape': shape,
                        'raw_json': data,
                    }
                except Exception:
                    pass
        except Exception:
            pass

    _use_visible = visible_browser and VIRTUAL_DISPLAY_READY
    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=not _use_visible)
            context = browser.new_context(
                user_agent=(
                    'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 '
                    '(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
                ),
                viewport={'width': 1920, 'height': 1080}
            )
            page = context.new_page()
            stealth_applied = apply_stealth(page)
            _debug_info['stealth_applied'] = stealth_applied
            page.on('response', handle_response)

            page.goto(url, timeout=30000)
            time.sleep(wait_seconds)  # ждём первичный рендер JS

            # Прокручиваем страницу ПОСТЕПЕННО, шаг за шагом, а не прыжком
            # сразу в конец - многие сайты вообще не добавляют раздел в код
            # страницы, пока он не попадёт в видимую область экрана
            # ("ленивая загрузка по прокрутке"); при прыжке сразу в конец
            # такие разделы просто "перепрыгиваются" и не подгружаются.
            viewport_height = page.evaluate("window.innerHeight") or 900
            current_position = 0
            stable_count = 0
            for _ in range(60):
                current_position += int(viewport_height * 0.8)
                page.evaluate(f"window.scrollTo(0, {current_position})")
                time.sleep(0.5)

                page_height = page.evaluate("document.body.scrollHeight")
                if current_position >= page_height:
                    stable_count += 1
                    if stable_count >= 2:
                        break
                else:
                    stable_count = 0

            page.evaluate("window.scrollTo(0, 0)")
            time.sleep(0.5)

            # Прокручиваем горизонтальные карусели/слайдеры (например, "Типы
            # планировок") - контент внутри них может не дорисовываться, пока
            # карточка не "проскроллена" в видимую область по горизонтали.
            try:
                h_count = page.evaluate("""
                    () => {
                        var all = document.querySelectorAll('body *');
                        var result = [];
                        for (var i = 0; i < all.length; i++) {
                            var el = all[i];
                            if (el.scrollWidth > el.clientWidth + 40 && el.clientWidth > 150) {
                                result.push(el);
                            }
                        }
                        result.forEach(function (el, idx) { el.setAttribute('data-__hscroll_target__', String(idx)); });
                        return result.length;
                    }
                """) or 0
            except Exception:
                h_count = 0

            for h_idx in range(min(h_count, 20)):
                try:
                    h_el = page.query_selector(f'[data-__hscroll_target__="{h_idx}"]')
                    if not h_el:
                        continue
                    max_scroll = h_el.evaluate("el => el.scrollWidth - el.clientWidth")
                    if not max_scroll or max_scroll <= 0:
                        continue
                    for step in range(1, 7):
                        pos = int(max_scroll * step / 6)
                        h_el.evaluate("(el, pos) => { el.scrollLeft = pos; }", pos)
                        time.sleep(0.4)
                except Exception:
                    continue

            popup_html_snapshots = []
            if expand_popups:
                popup_html_snapshots = _expand_detail_popups_playwright(page)

            html = page.content()
            browser.close()

        # Текст из открывшихся окон/вкладок
        if popup_html_snapshots:
            extra_texts = []
            for snapshot in popup_html_snapshots:
                extracted = extract_text_from_html(snapshot)
                if extracted:
                    extra_texts.append(extracted)
            if extra_texts:
                combined = ' '.join(extra_texts)
                injection = f'<div id="__expanded_popups__">{combined}</div>'
                if '</body>' in html:
                    html = html.replace('</body>', injection + '</body>')
                else:
                    html = html + injection

        # Текст, пойманный напрямую из JSON-ответов сервера сайта
        if network_texts:
            seen = set()
            unique_texts = []
            for t in network_texts:
                if t not in seen:
                    seen.add(t)
                    unique_texts.append(t)
            combined_network = '. '.join(unique_texts)
            injection = f'<div id="__network_data__">{combined_network}</div>'
            if '</body>' in html:
                html = html.replace('</body>', injection + '</body>')
            else:
                html = html + injection

        _debug_info['engine'] = 'playwright'
        _debug_info['playwright_network_json_responses_seen'] = network_json_responses_seen[0]
        _debug_info['playwright_network_json_responses_parsed'] = network_json_responses_parsed[0]
        _debug_info['playwright_network_texts_found'] = len(network_texts)
        _debug_info['playwright_network_json_endpoints'] = list(network_json_endpoints.values())
        _debug_info['final_html_len'] = len(html) if html else 0
        _debug_info['visible_browser_used'] = visible_browser

        return html
    except Exception as e:
        _debug_info['engine'] = 'playwright'
        _debug_info['fatal_error'] = str(e)
        st.warning(f"⚠️ Ошибка при Playwright-рендеринге {url}: {str(e)}")
        return None


def _looks_undercooked(html):
    """
    Эвристика: похоже ли, что страница - это SPA-заглушка, где основной
    контент ещё не отрисован (собран JS-ом на клиенте), а не отдан сервером.
    """
    if not html:
        return True

    text_len = len(extract_text_from_html(html))
    if text_len < 400:
        return True

    # Типичные маркеры пустых корневых контейнеров SPA-фреймворков
    spa_markers = [
        '<div id="__next"></div>',
        '<div id="app"></div>',
        '<div id="root"></div>',
        'you need to enable javascript',
        'включите javascript',
    ]
    html_lower = html.lower()
    return any(marker in html_lower for marker in spa_markers)


# Функция для получения текста с сайта: сначала быстрый requests,
# и, если похоже на SPA с пустым содержимым (или включён принудительный режим),
# переходим на рендеринг через headless-браузер. Playwright используется в
# приоритете (надёжнее ловит сетевые JSON-ответы), Selenium - как резерв,
# если Playwright не установлен.
def get_website_text(url, force_js=False, expand_popups=True, visible_browser=False):
    _debug_info.clear()
    html = None

    if not force_js:
        html = get_website_text_requests(url)

    used_js_rendering = force_js or _looks_undercooked(html)
    _debug_info['used_js_rendering'] = used_js_rendering
    _debug_info['requests_only_html_len'] = len(html) if html else 0

    if used_js_rendering:
        rendered_html = None
        if PLAYWRIGHT_AVAILABLE:
            rendered_html = get_website_text_playwright(
                url, expand_popups=expand_popups, visible_browser=visible_browser
            )
        if not rendered_html and SELENIUM_AVAILABLE:
            rendered_html = get_website_text_rendered(
                url, expand_popups=expand_popups, visible_browser=visible_browser
            )
        if rendered_html:
            html = rendered_html

    return html

# Функция для восстановления границ предложений в тексте, извлечённом
# из PDF. PDF-презентации почти никогда не хранят реальную структуру
# предложений - при извлечении текста заголовок, подпись и следующий абзац
# запросто "слипаются" в одну строку без всякого разделителя между ними,
# либо разделены только переводом строки, который потом схлопывается
# в обычный пробел при дальнейшей очистке - и граница исчезает без следа.
# Без восстановленных точек вся последующая логика (extract_sentences_with_
# keywords и т.п.), которая делит текст на "предложения" именно по [.!?],
# на деле работает с гигантскими склейками из нескольких абзацев - отсюда
# и жалоба "в каждый раздел попадает много лишнего". Эта функция чинит
# именно это - восстанавливает точки на вероятных границах, ДО того как
# текст попадёт в дальнейшую обработку по ключевым словам.
def _restore_pdf_sentence_boundaries(text):
    if not text:
        return text

    # 1. Перевод строки, за которым сразу идёт заглавная буква, цифра или
    #    открывающая кавычка - почти всегда начало нового заголовка/абзаца/
    #    пункта списка, а не перенос слова посреди фразы. Считаем такой
    #    перевод строки границей предложения.
    text = re.sub(r'\n+(?=[А-ЯЁA-Z0-9«"])', '. ', text)
    # Оставшиеся переводы строк (перенос посреди фразы) - просто пробел
    text = re.sub(r'\n+', ' ', text)

    # 2. Маркеры пунктов списка в этих PDF (символ "џ" перед пунктом) -
    #    тоже граница между мыслями, даже если перед ним нет пробела/точки
    text = re.sub(r'(?<=[а-яёa-z0-9%])\s*џ', '. ', text)
    text = re.sub(r'^\s*џ\s*', '', text)  # маркер в самом начале текста - просто убираем

    # 3. Строчная буква, вплотную (без пробела и без знака препинания)
    #    переходящая в заглавную - пример именно из вашего описания:
    #    "...пО..." (конец одного предложения слипся с началом следующего,
    #    например "оттенков.Нижние этажи" или "оттенковНижние этажи" без
    #    точки вовсе). Это практически всегда потерянная граница
    #    предложения - в норме на стыке двух русских слов заглавная буква
    #    посреди строки без пробела не появляется.
    text = re.sub(r'(?<=[а-яё])(?=[А-ЯЁ])', '. ', text)

    # 4. Схлопываем пробелы и убираем задвоенные точки, которые могли
    #    возникнуть на стыке уже существующей пунктуации и наших вставок
    text = re.sub(r'\s+', ' ', text)
    text = re.sub(r'\.{2,}', '.', text)
    text = re.sub(r'\.\s*\.', '.', text)
    text = re.sub(r'\s+\.', '.', text)
    text = text.strip()

    return text


# Функция для извлечения текста из PDF
def extract_text_from_pdf(file):
    try:
        if not PyPDF2:
            return "Ошибка: pypdf/PyPDF2 не установлен"
        
        pdf_reader = PyPDF2.PdfReader(file)
        text = ""
        for page in pdf_reader.pages:
            text += page.extract_text() + " "

        # Пост-обработка: на инфографических слайдах ("Цифры и факты" и т.п.)
        # крупное число и мелкая подпись рядом с ним - это два отдельных
        # визуальных блока, и уже в самом PDF между ними нет пробела в потоке
        # текста ("4корпуса", "276машино-мест", "18–40 м²площадь апартаментов").
        # Вставляем пробел на границе цифра->буква и буква->цифра, чтобы такие
        # слайды не превращались в нечитаемую "кашу" из цифр и слов.
        # Числа с разделителями (2,76 / 1 000 / 18–40) не разбиваются, т.к.
        # запятая/дефис/пробел между цифрами уже разделяют их сами по себе -
        # эта замена трогает только стык "буква вплотную к цифре" и обратно.
        # Вставляем пробел на границе цифра->буква и буква->цифра (см. выше)
        text = re.sub(r'(?<=[0-9])(?=[А-Яа-яЁёA-Za-z])', ' ', text)
        text = re.sub(r'(?<=[А-Яа-яЁёA-Za-z])(?=[0-9])', ' ', text)

        # Отдельно: единицы измерения с надстрочными символами (м², м³) не
        # попадают под "цифра/буква", т.к. ²/³ - не обычная цифра. А единицы
        # без надстрочных символов (м, га, см, шт и т.п.), стоящие сразу
        # после числа, приклеиваются к СЛЕДУЮЩЕМУ слову (напр. "2,76 мвысота
        # потолков", "18–40 м²площадь апартаментов") - здесь границы цифр
        # уже нет, это стык "единица измерения + новое слово", распознаём
        # по списку типичных для проектных деклараций единиц.
        units_pattern = r'(?:м²|м³|м2|м3|га|кг|см|мм|шт|%)'
        text = re.sub(
            r'(\d[.,]?\d*\s?' + units_pattern + r')(?=[А-Яа-яЁёA-Z])',
            r'\1 ',
            text
        )

        # Восстанавливаем границы предложений - без этого шага дальнейшее
        # деление текста на "предложения" по точкам работает с огромными
        # склейками из нескольких абзацев, и в каждое поле итоговой таблицы
        # подмешивается много не относящегося к нему текста
        text = _restore_pdf_sentence_boundaries(text)

        return text
    except Exception as e:
        return f"Ошибка при чтении PDF: {str(e)}"

# Функция для извлечения текста из DOCX
def extract_text_from_docx(file):
    try:
        if not docx:
            return "Ошибка: python-docx не установлен"
        
        doc = docx.Document(file)
        text = ""
        for paragraph in doc.paragraphs:
            text += paragraph.text + " "
        return text
    except Exception as e:
        return f"Ошибка при чтении DOCX: {str(e)}"

# Функция для извлечения текста из XLSX
def extract_text_from_xlsx(file):
    try:
        if not openpyxl:
            return "Ошибка: openpyxl не установлен"
        
        workbook = openpyxl.load_workbook(file, data_only=True)
        text = ""
        for sheet_name in workbook.sheetnames:
            sheet = workbook[sheet_name]
            for row in sheet.iter_rows(values_only=True):
                row_text = " ".join([str(cell) for cell in row if cell is not None])
                if row_text:
                    text += row_text + " "
        return text
    except Exception as e:
        return f"Ошибка при чтении XLSX: {str(e)}"

# Функция для извлечения текста из документа
def extract_text_from_document(file):
    file_extension = os.path.splitext(file.name)[1].lower()
    
    if file_extension == '.pdf':
        return extract_text_from_pdf(file)
    elif file_extension == '.docx':
        return extract_text_from_docx(file)
    elif file_extension in ['.xlsx', '.xls']:
        return extract_text_from_xlsx(file)
    else:
        return f"Неподдерживаемый формат: {file_extension}"

# Функция для извлечения текстовой информации из HTML
def extract_text_from_html(html):
    if not html:
        return ""
    
    soup = BeautifulSoup(html, 'html.parser')
    
    # Удаляем скрипты и стили
    for script in soup(["script", "style", "noscript", "meta", "link", "svg", "path"]):
        script.decompose()
    
    # Удаляем элементы с определенными классами и атрибутами
    for element in soup.find_all(['form', 'button', 'input', 'select', 'textarea']):
        element.decompose()
    
    # Классы, однозначно указывающие на служебные/рекламные блоки
    interactive_classes = [
        'btn', 'button', 'form', 'input', 'modal', 'popup', 'cookie',
        'feedback', 'callback', 'order', 'request', 'consultation',
        'social', 'share', 'like', 'comment', 'subscribe', 'newsletter',
        'slider', 'carousel', 'pagination',
        'tooltip', 'alert', 'notification',
        'header', 'footer', 'sidebar', 'widget', 'banner', 'ad', 'promo'
    ]

    # Классы-переключатели навигации (сама навигация, НЕ содержимое вкладки/аккордеона)
    nav_only_classes = ['nav', 'navbar', 'menu', 'dropdown', 'accordion-title',
                         'tab-nav', 'tabs-nav', 'tab-link', 'tab-title', 'tab-header']

    for element in soup.find_all(class_=True):
        if element is None:
            continue
        try:
            classes = element.get('class', [])
            if classes:
                for cls in classes:
                    cls_lower = cls.lower()
                    # Полное удаление служебных блоков (рекламa, формы и т.п.)
                    if any(interactive in cls_lower for interactive in interactive_classes):
                        # ВАЖНО: слова вроде "header"/"banner"/"widget" часто входят
                        # как ПОДСТРОКА в автосгенерированные имена CSS-классов
                        # (например "Layout_header__a1B2c" у Next.js/React) - такой
                        # класс может стоять на ОГРОМНОМ контейнере, оборачивающем
                        # большую часть страницы, а не только на настоящей рекламе.
                        # Раньше при совпадении по ключевому слову ("акция", "скидка"
                        # и т.п.) элемент удалялся ПОЛНОСТЬЮ без всякой проверки его
                        # структуры - если совпадение происходило на таком большом
                        # контейнере (а слово "акция"/"скидка" на сайте недвижимости
                        # встречается почти всегда хоть где-то), это стирало текст
                        # ВСЕЙ страницы целиком.
                        # Настоящий рекламный баннер/кнопка - это "плоский" блок без
                        # вложенных абзацев/заголовков/пунктов списка. Если внутри
                        # элемента есть несколько таких вложенных тегов - это точно
                        # не баннер, а часть содержимого страницы, и его нельзя
                        # удалять по ключевому слову вне зависимости от длины текста.
                        nested_content_tags = element.find_all(
                            ['p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'li', 'article', 'section']
                        )
                        if len(nested_content_tags) <= 1:
                            text = element.get_text(strip=True)
                            if len(text) < 80 or any(
                                tech in text.lower() for tech in
                                ['заказать', 'обратный звонок', 'отправить', 'подписаться', 'скидка', 'акция']
                            ):
                                element.decompose()
                                break
                    # Удаляем только сами переключатели навигации (кнопки/ссылки/заголовки вкладок),
                    # но НЕ трогаем div/section с содержимым вкладки, даже если в классе есть "tab"
                    if any(nav_cls in cls_lower for nav_cls in nav_only_classes) and element.name in ['a', 'li', 'button', 'span']:
                        element.decompose()
                        break
        except (AttributeError, TypeError):
            continue
    
    # ------------------------------------------------------------------
    # КЛЮЧЕВОЙ ФИКС "СЛИПАНИЯ" ТЕКСТА
    # ------------------------------------------------------------------
    # Решение: пока структура документа ещё видна (до get_text), помечаем
    # конец каждого блочного тега явным маркером. После получения текста
    # маркер превращается в точку - настоящую границу предложения.
    BLOCK_LEVEL_TAGS = [
        'p', 'div', 'li', 'section', 'article', 'header', 'footer', 'main',
        'h1', 'h2', 'h3', 'h4', 'h5', 'h6',
        'tr', 'td', 'th', 'blockquote', 'br', 'ul', 'ol', 'figcaption'
    ]
    for tag in soup.find_all(BLOCK_LEVEL_TAGS):
        tag.append(' <<SEP>> ')

    # Получаем текст
    text = soup.get_text(separator=' ', strip=True)

    # Превращаем маркеры блоков в точки - границы предложений
    text = re.sub(r'\s*(?:<<SEP>>\s*)+', '. ', text)

    # Очищаем от лишних пробелов и дублирующихся точек
    text = re.sub(r'\s+', ' ', text).strip()
    text = re.sub(r'(?:\s*\.\s*){2,}', '. ', text)   # ". . ." -> ". "
    text = re.sub(r'^\.\s*', '', text)                # точка в самом начале
    text = re.sub(r'\s+([.!?,;:])', r'\1', text)      # пробел перед знаком препинания

    return text

# Дополнительное очищение текста
def clean_technical_text(text):
    """Очищает текст от технических данных и мусора"""
    if not text:
        return text
    
    # Удаляем JSON-подобные структуры
    text = re.sub(r'\[\{[^\]]+\}\]', ' ', text)
    text = re.sub(r'\{[^{}]*"[^"]*"[^{}]*\}', ' ', text)
    
    # Удаляем строки с техническими данными
    text = re.sub(r'"lid":"[^"]+"', ' ', text)
    text = re.sub(r'"ls":"[^"]+"', ' ', text)
    text = re.sub(r'"li_[^"]+":"[^"]+"', ' ', text)
    text = re.sub(r'\\u[0-9a-fA-F]{4}', ' ', text)
    
    # Удаляем строки с URL-кодировкой
    text = re.sub(r'%[0-9a-fA-F]{2}', ' ', text)
    
    # Удаляем строки с техническими маркерами
    text = re.sub(r'\[{"[^"]+"[^\]]+\}\]', ' ', text)
    
    # Очищаем от лишних пробелов
    text = re.sub(r'\s+', ' ', text)
    
    # Удаляем строки, которые являются техническими данными
    lines = text.split('. ')
    cleaned_lines = []
    for line in lines:
        line = line.strip()
        if not line:
            continue
        # Пропускаем строки, содержащие только технические данные
        if re.match(r'^[0-9]+$', line):
            continue
        if re.match(r'^[a-f0-9]{8,}$', line):
            continue
        # Пропускаем строки с техническими маркерами
        if 'lid' in line or 'ls' in line or 'li_' in line:
            continue
        cleaned_lines.append(line)
    
    return '. '.join(cleaned_lines)
 
# ============================================================================
# 1. ОБЩИЙ (не привязанный к конкретному полю) список признаков рекламной "воды".
#    Эти паттерны характерны для сайтов ЖК практически любого застройщика,
#    поэтому их можно применять универсально, независимо от того, какое поле
#    вы чистите (отделка, планировки, инфраструктура и т.д.)
# ============================================================================
 
GENERIC_MARKETING_NOISE_PATTERNS = [
    # Эмоционально-рекламные обороты про "философию" и "образ жизни"
    r'философи[а-я]*\s*(современного\s*)?город[а-я]*',
    r'образ[а-я]*\s*современного\s*дома',
    r'продуман[а-я]*\s*(и\s*)?цельн[а-я]*\s*сред[а-я]*',
    r'продуман[а-я]*\s*городск[а-я]*\s*сред[а-я]*',
    r'эстетик[а-я]*\s*и\s*функциональност[а-я]*',
    r'красот[а-я]*,?\s*удобств[а-я]*\s*и\s*технологи[а-я]*',
    r'точн[а-я]*\s*баланс[а-я]*',
    r'воздух\s*и\s*объ[её]м',
    r'ощущени[а-я]*\s*преемственност[а-я]*',
    r'крепк[а-я]*\s*фундамент[а-я]*',
    r'современн[а-я]*\s*ритм[а-я]*',
    r'престижн[а-я]*\s*мест[а-я]*\s*для\s*жизни',
    r'выразительн[а-я]*\s*архитектур[а-я]*',
    r'актуальн[а-я]*\s*дизайнерск[а-я]*\s*решени[а-я]*',
    r'сдержанн[а-я]*\s*архитектур[а-я]*',
    r'характер[а-я]*\s*дома',
 
    # CTA / служебные блоки, которые иногда всё же проходят через html-очистку
    r'заказать\s*обратный\s*звонок',
    r'позвоним\s*в\s*течение\s*\d*\s*минут',
    r'узнать\s*подробнее',
    r'оставьте?\s*заявку',
    r'записаться\s*на\s*просмотр',
    r'получить\s*консультаци[а-я]*',
    r'скачать\s*презентаци[а-я]*',
    r'можно\s*включить\s*в\s*ипотеку',
]
 
# Слова-индикаторы "воды" на уровне отдельных лексем (используются вместе
# со STRONG-словами конкретного поля — см. ниже)
GENERIC_MARKETING_NOISE_WORDS = [
    'выразительн', 'продуман', 'философ', 'гармонич', 'атмосфер',
    'уникальн', 'эстетик', 'вдохновля', 'наслажда', 'преемственност',
    'концепция', 'символическ',
]
 
# ============================================================================
# 2. STRONG-слова по конкретным полям — узкие термины, которые почти всегда
#    означают, что предложение содержит реальные данные, а не рекламу.
#    Дополняйте эти списки под свои поля по мере обнаружения новых кейсов.
# ============================================================================

STRONG_KEYWORDS_BY_FIELD = {
    'Наличие отделки': [
        # Тип/степень отделки - однозначные маркеры темы
        'предчистов', 'чистовая отделка', 'чистовой отделк', 'черновая отделка',
        'подчистов', 'подчистовая отделка', 'подчистовой отделк', 'черновая отделк',
        'черновой отделк', 'white box', 'уайт бокс', ' wb ', 'под ключ',
        'финишная отделка', 'финишной отделк', 'финишн отделк',
        'дизайнерская отделка', 'дизайнерский ремонт',
        # Наличие/отсутствие - тоже однозначные маркеры
        'без отделки', 'с отделкой', 'с ремонтом', 'без ремонта',
        'отделка входит', 'отделка не входит', 'отделка включена',
        'отделка не включена', 'отделка предусмотрена', 'отделка не предусмотрена',
        'ремонт предусмотрен', 'ремонт не предусмотрен',
        'выполнена отделка', 'выполнен ремонт', 'квартиры сдаются с',
        'квартиры сдаются без', 'входит в стоимость', 'включена в стоимость',
        'готов к отделке', 'готовы к отделке', 'готовы к финишной отделке',
        # Конкретные материалы/работы, которые почти всегда упоминаются
        # именно в контексте отделки квартиры (не общего маркетинга)
        'стяжк', 'шпаклев', 'штукатур', 'напольное покрыти',
        'подрозетник', 'электрощит', 'электромонтаж',
        'ламинат', 'паркет', 'плитк', 'обои', 'обойн',
        'ламинат 21 класса', 'ламинат 22 класса', 
        'ламинат 23 класса', 'ламинат 31 класса', 
        'ламинат 32 класса', 'ламинат 33 класса', 
        'ламинат 34 класса', 'ламинат 21-го класса', 
        'ламинат 22-го класса', 'ламинат 23-го класса', 
        'ламинат 31-го класса', 'ламинат 32-го класса', 
        'ламинат 33-го класса', 'ламинат 34-го класса',
        'межкомнатных перегородок', 'входной металлической двери',
        'потолок без отделки', 'стены готовы', 'полы готовы',
        # Работы по отделке (все падежи, включая слипшиеся)
        'стяжк', 'шумоизоляц', 'звукоизоляц', 'гидроизоляц',
        'штукатур', 'шпаклев', 'покраск', 'обои', 'обойн',
        'плитк', 'ламин', 'паркет',
        'потолок без отделки', 'стены готовы', 'полы готовы',
        'межкомнатных дверей', 'входной двери',
        'отопительные приборы', 'электрический щиток',
        'сантехническое оборудование', 'разводка электрики',
    ],
    'Планировка квартир': [
        'мастер-спальн', 'гардеробн', 'кладов', 'санузел', 'санузл',
        'терраса', 'лоджи', 'балкон', 'дюплекс', 'двухуровнев',
        'кв.м', 'м2', 'кв. м',
    ],
    # можно добавлять новые поля по мере необходимости
}
 
def _is_all_caps_heading(sentence: str) -> bool:
    """
    Определяет строки-заголовки/CTA сайта, набранные КАПСОМ
    (например 'ЗАКАЗАТЬ ОБРАТНЫЙ ЗВОНОК', 'КОНЦЕПЦИЯ ПРОЕКТА').
    Такие фрагменты почти никогда не несут полезных данных сами по себе.
    """
    letters = re.sub(r'[^А-ЯA-ZЁ]', '', sentence.upper())
    letters_only_orig = re.sub(r'[^А-Яа-яA-Za-zЁё]', '', sentence)
    if len(letters_only_orig) < 6:
        return False
    # доля заглавных букв среди всех букв предложения
    upper_ratio = sum(1 for ch in letters_only_orig if ch.isupper()) / len(letters_only_orig)
    return upper_ratio > 0.7
 
def clean_extracted_text(raw_text: str, field_name: str = "", extra_strong_keywords=None) -> str:
    """
    Вторая, "тонкая" очистка уже извлечённого текста конкретного поля.
 
    Параметры:
        raw_text: строка, которая уже лежит в info['Название поля']
                  (результат работы extract_sentences_with_keywords /
                  extract_all_finish_sentences и т.п.)
        field_name: имя поля — используется, чтобы подставить подходящий
                    список STRONG-слов из STRONG_KEYWORDS_BY_FIELD.
        extra_strong_keywords: список дополнительных "сильных" слов,
                    если нужно расширить/переопределить список для поля
                    прямо в вызове, без правки словаря выше.
 
    Возвращает: очищенную строку в том же формате ("Предложение1. Предложение2.")
    """
    if not raw_text:
        return raw_text
 
    strong_keywords = list(STRONG_KEYWORDS_BY_FIELD.get(field_name, []))
    if extra_strong_keywords:
        strong_keywords.extend(extra_strong_keywords)
 
    sentences = re.split(r'(?<=[.!?])\s+', raw_text.strip())
    kept = []
 
    for sentence in sentences:
        sentence = sentence.strip(' .')
        if not sentence:
            continue
 
        sentence_lower = sentence.lower()
 
        # 1. Явные КАПС-заголовки/CTA — выбрасываем сразу
        if _is_all_caps_heading(sentence):
            continue
 
        # 2. Есть ли "сильное" слово по теме поля - если да, оставляем без вопросов
        has_strong = any(keyword_in_text(kw, sentence_lower) for kw in strong_keywords)
        if has_strong:
            kept.append(sentence)
            continue

        # 3. Если для этого поля есть курированный список "сильных" слов -
        #    значит мы точно знаем, как выглядит релевантное предложение,
        #    и НЕ оставляем предложение "на всякий случай". Строго режем
        #    всё, что не подтверждено ключевым словом из списка поля.
        if strong_keywords:
            continue

        # 4. Для полей БЕЗ курированного списка (страховка от полной
        #    потери данных там, где список ещё не составлен) - старое,
        #    более мягкое поведение: режем только явную рекламную "воду",
        #    остальное оставляем как есть.
        is_noise = any(re.search(p, sentence_lower) for p in GENERIC_MARKETING_NOISE_PATTERNS)
        if not is_noise:
            noise_word_hits = sum(1 for w in GENERIC_MARKETING_NOISE_WORDS if keyword_in_text(w, sentence_lower))
            # если "водяных" слов несколько и нет ни одного сильного - тоже похоже на рекламу
            is_noise = noise_word_hits >= 2

        if is_noise:
            continue

        # Ничего подозрительного не нашли - оставляем предложение как есть
        kept.append(sentence)
 
    if not kept:
        return ""
 
    cleaned = '. '.join(s.rstrip('.') for s in kept) + '.'
    return cleaned
 
def clean_all_fields(info: dict) -> dict:
    """
    Прогоняет clean_extracted_text по всем текстовым полям словаря info
    (результат extract_info_from_text), используя имя поля как ключ
    для подбора STRONG-слов. Поля, для которых явного списка нет,
    всё равно чистятся от общего рекламного мусора (GENERIC_*).
    """
    cleaned_info = dict(info)
    for key, value in info.items():
        if isinstance(value, str) and len(value) > 30:  # короткие значения (числа, статусы) не трогаем
            cleaned_info[key] = clean_extracted_text(value, field_name=key)
    return cleaned_info

def clean_value(value):
    """Очищает значение от технического мусора"""
    if isinstance(value, str):
        # Удаляем JSON-подобные структуры
        value = re.sub(r'\[\{[^\]]+\}\]', ' ', value)
        value = re.sub(r'\{[^{}]*"[^"]*"[^{}]*\}', ' ', value)
        # Удаляем технические маркеры
        value = re.sub(r'"lid":"[^"]+"', ' ', value)
        value = re.sub(r'"ls":"[^"]+"', ' ', value)
        value = re.sub(r'"li_[^"]+":"[^"]+"', ' ', value)
        # Очищаем от лишних пробелов
        value = re.sub(r'\s+', ' ', value).strip()
    return value

# Функция для поиска и извлечения данных
def extract_value(text, patterns, default=""):
    """Ищет паттерны в тексте и возвращает найденное значение"""
    if not text:
        return default
    
    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            if match.groups():
                value = match.group(1).strip()
                value = re.sub(r'[;,:]\s*$', '', value)
                if value:
                    return value
            else:
                value = match.group(0).strip()
                return value
    
    return default

# Функция для форматирования чисел с плавающей точкой (1 знак после запятой)
def format_number_1(value, decimals=1):
    """Форматирует число с запятой вместо точки"""
    if value is None:
        return ""
    try:
        return f"{float(value):.{decimals}f}".replace('.', ',')
    except:
        return str(value)

# Функция для форматирования чисел с плавающей точкой (2 знака после запятой)
def format_number_2(value, decimals=2):
    """Форматирует число с запятой вместо точки"""
    if value is None:
        return ""
    try:
        return f"{float(value):.{decimals}f}".replace('.', ',')
    except:
        return str(value)

# Функция для извлечения списка материалов
def extract_materials(text, material_list):
    """Извлекает материалы из текста"""
    found = []
    for material in material_list:
        if material.lower() in text.lower():
            context = extract_value(text, [f'[^.!?]*{material}[^.!?]*'])
            if context:
                found.append(context)
    
    return '; '.join(found[:3]) if found else ""

##################################################################################################################################################

# Функция для извлечения информации по шаблону
def extract_info_from_text(text, source_name=""):
    info = {
        'Источник': source_name,
        'Статус': 'Успешно'
    }
    
    if not text:
        info['Статус'] = 'Нет данных'
        return info
    
    # Универсальная функция для поиска значений с контекстом
    def smart_extract(pattern, context_chars=150, priority_keywords=None, require_context=False):
        """Расширенный поиск с контекстом и приоритетами"""
        if not text:
            return ""
        
        # Если есть приоритетные ключевые слова, ищем сначала их
        if priority_keywords:
            for keyword in priority_keywords:
                if keyword_in_text(keyword, text.lower()):
                    idx = find_keyword_in_text(keyword, text.lower())
                    start = max(0, idx - context_chars)
                    end = min(len(text), idx + len(keyword) + context_chars)
                    context = text[start:end].strip()
                    # Проверяем, что нет отрицания
                    if not any(neg in context.lower() for neg in ['нет', 'не предусмотрен', 'отсутствует', 'без']):
                        return context
                    else:
                        return ""
        
        # Стандартный поиск по паттернам
        for p in pattern if isinstance(pattern, list) else [pattern]:
            matches = re.finditer(p, text, re.IGNORECASE | re.DOTALL)
            for match in matches:
                if match.groups():
                    value = match.group(1).strip()
                    if value:
                        value = re.sub(r'[;,:]\s*$', '', value)
                        # Проверяем контекст, если требуется
                        if require_context:
                            start = max(0, match.start() - 50)
                            end = min(len(text), match.end() + 50)
                            context = text[start:end]
                            if any(neg in context.lower() for neg in ['нет', 'не предусмотрен', 'отсутствует']):
                                continue
                        return value
                else:
                    value = match.group(0).strip()
                    return value
        return ""
    
    # Функция для извлечения бинарных значений (1/0)
    def extract_binary(keywords, check_context=True):
        """Проверяет наличие ключевых слов в тексте"""
        for keyword in keywords if isinstance(keywords, list) else [keywords]:
            if keyword_in_text(keyword, text.lower()):
                if check_context:
                    idx = find_keyword_in_text(keyword, text.lower())
                    start = max(0, idx - 30)
                    end = min(len(text), idx + len(keyword) + 30)
                    context = text[start:end].lower()
                    if any(neg in context for neg in ['нет', 'не предусмотрен', 'отсутствует', 'без', 'no']):
                        return "0"
                return "1"
        return ""
    
    # Функция для сбора списка элементов
    def extract_list(items_dict, context_keywords=None):
        """Собирает элементы из текста"""
        found = []
        for item, keywords in items_dict.items():
            keywords_list = keywords if isinstance(keywords, list) else [keywords]
            for keyword in keywords_list:
                if keyword_in_text(keyword, text.lower()):
                    # Проверяем контекст
                    idx = find_keyword_in_text(keyword, text.lower())
                    start = max(0, idx - 40)
                    end = min(len(text), idx + len(keyword) + 40)
                    context = text[start:end]
                    if not any(neg in context.lower() for neg in ['нет', 'не предусмотрен', 'отсутствует']):
                        if context_keywords and any(kw in context.lower() for kw in context_keywords):
                            found.append(f"{item}: {context.strip()[:100]}")
                        else:
                            found.append(item)
                    break
        return '; '.join(found) if found else ""
    
    # ============ ПРОЕКТ ============
    
    info['Проект'] = st.session_state.get('project_name', '')
    
    # ============ МАТЕРИАЛЫ ФАСАДА ============
    
    # Расширенный список ключевых слов для материалов фасада (все возможные формы)
    facade_keywords = [
        # Основные термины (все падежи)
        'фасад', 'фасада', 'фасаду', 'фасадом', 'фасаде',
        'фасады', 'фасадов', 'фасадам', 'фасадами', 'фасадах',
        'фасадный', 'фасадная', 'фасадное', 'фасадные', 'фасадного',
        'фасадной', 'фасадных', 'фасадным', 'фасадную',
        'отделка фасада', 'отделки фасада', 'отделкой фасада', 'отделке фасада',
        'отделку фасада', 'облицовка фасада', 'облицовки фасада',
        'облицовкой фасада', 'облицовке фасада', 'облицовку фасада',
        'материал фасада', 'материалы фасада', 'материалом фасада',
        'внешняя отделка', 'наружная отделка', 'наружной отделки',
        'экстерьер', 'экстерьера', 'экстерьером', 'экстерьере',
        # ===== ШТУКАТУРКА =====
        'штукатурка', 'штукатурки', 'штукатурку', 'штукатуркой', 'штукатурке',
        'декоративная штукатурка', 'декоративной штукатурки', 'декоративную штукатурку',
        'фасадная штукатурка', 'фасадной штукатурки', 'фасадную штукатурку',
        'мокрый фасад', 'мокрого фасада', 'мокрому фасаду', 'мокрым фасадом',
        'штукатурный фасад', 'штукатурные фасады',
        'минеральная штукатурка', 'акриловая штукатурка', 'силиконовая штукатурка',
        'силикатная штукатурка', 'цементная штукатурка', 'фактурная штукатурка',
        'цветная штукатурка', 'колерованная штукатурка',
        # ===== КЕРАМОГРАНИТ =====
        'керамогранит', 'керамогранита', 'керамогранитом', 'керамограните',
        'керамогранитный', 'керамогранитная', 'керамогранитные', 'керамогранитного',
        'керамический гранит', 'керамического гранита', 'керамическим гранитом',
        'керамогранитные плиты', 'керамогранитных плит', 'керамогранитными плитами',
        'керамогранитные панели', 'керамогранитных панелей',
        'плитка керамогранитная', 'керамогранит на фасаде',
        # ===== КИРПИЧ =====
        'кирпич', 'кирпича', 'кирпичу', 'кирпичом', 'кирпиче',
        'кирпичный', 'кирпичная', 'кирпичное', 'кирпичные', 'кирпичного',
        'кирпичной', 'кирпичных', 'кирпичным', 'кирпичную',
        'керамический кирпич', 'керамического кирпича', 'керамическим кирпичом',
        'клинкерный кирпич', 'клинкерного кирпича', 'клинкерным кирпичом',
        'клинкер', 'клинкера', 'клинкером', 'клинкере',
        'клинкерный', 'клинкерная', 'клинкерные', 'клинкерного',
        'клинкерная плитка', 'клинкерной плитки', 'клинкерные панели',
        'кирпичная кладка', 'кирпичной кладки', 'кирпичную кладку',
        'облицовочный кирпич', 'облицовочного кирпича', 'облицовочным кирпичом',
        'керамический блок', 'керамических блоков', 'керамические блоки',
        'силикатный кирпич', 'силикатного кирпича', 'гиперпрессованный кирпич',
        'керамика', 'керамический', 'керамическая', 'керамические',
        # ===== КАМЕНЬ =====
        'натуральный камень', 'натурального камня', 'натуральным камнем',
        'природный камень', 'природного камня', 'природным камнем',
        'гранит', 'гранита', 'гранитом', 'граните',
        'гранитный', 'гранитная', 'гранитные', 'гранитного',
        'мрамор', 'мрамора', 'мрамором', 'мраморе',
        'мраморный', 'мраморная', 'мраморные', 'мраморного',
        'песчаник', 'песчаника', 'песчаником', 'песчанике',
        'травертин', 'травертина', 'травертином', 'травертине',
        'искусственный камень', 'искусственного камня', 'искусственным камнем',
        'агломерат', 'агломерата', 'агломератом', 'агломерате',
        'агломератный', 'агломератная', 'агломератные',
        'каменная облицовка', 'каменной облицовки', 'каменную облицовку',
        'каменные панели', 'каменных панелей',
        # ===== БЕТОН И ФИБРОЦЕМЕНТ =====
        'архитектурный бетон', 'архитектурного бетона', 'архитектурным бетоном',
        'декоративный бетон', 'декоративного бетона', 'декоративным бетоном',
        'фактурный бетон', 'фактурного бетона', 'фактурным бетоном',
        'фибробетон', 'фибробетона', 'фибробетоном', 'фибробетоне',
        'фибробетонный', 'фибробетонная', 'фибробетонные', 'фибробетонного',
        'фибробетонные плиты', 'фибробетонных плит', 'фибробетонные панели',
        'фиброцемент', 'фиброцемента', 'фиброцементом', 'фиброцементе',
        'фиброцементный', 'фиброцементная', 'фиброцементные', 'фиброцементного',
        'фиброцементные плиты', 'фиброцементных плит', 'фиброцементные панели',
        'цементно-волокнистый', 'цементно-волокнистые плиты',
        'стеклофибробетон', 'стеклофибробетона', 'стеклофибробетоном',
        'стеклофибробетонные панели', 'стеклофибробетонных панелей',
        # ===== МЕТАЛЛ И КАССЕТЫ =====
        'металлокассеты', 'металлокассет', 'металлокассетами', 'металлокассетах',
        'металлические кассеты', 'металлических кассет', 'металлическими кассетами',
        'алюминиевые кассеты', 'алюминиевых кассет', 'алюминиевыми кассетами',
        'кассетный фасад', 'кассетного фасада', 'кассетные фасады',
        'алюминий', 'алюминия', 'алюминием', 'алюминии',
        'алюминиевый', 'алюминиевая', 'алюминиевые', 'алюминиевого',
        'алюминиевые панели', 'алюминиевых панелей', 'алюминиевыми панелями',
        'стальной', 'стальная', 'стальные', 'стального',
        'стальные панели', 'стальных панелей', 'стальными панелями',
        'медные панели', 'медных панелей', 'медными панелями',
        'цинк-титан', 'цинка-титана', 'цинком-титаном',
        'титан-цинк', 'титана-цинка', 'титаном-цинком',
        'медные листы', 'медных листов',
        # ===== КОМПОЗИТ =====
        'композитные панели', 'композитных панелей', 'композитными панелями',
        'композит', 'композита', 'композитом', 'композите',
        'композитный', 'композитная', 'композитное', 'композитные',
        'алюкобонд', 'алюкобонда', 'алюкобондом', 'алюкобонде',
        'HPL панели', 'HPL-панели', 'HPL панелей', 'HPL-панелей',
        'кровельные панели', 'кровельных панелей',
        'сэндвич-панели', 'сэндвич-панелей', 'сэндвич-панелями',
        'сендвич-панели', 'сендвич-панелей', 'сендвич-панелями',
        'термопанели', 'термопанелей', 'термопанелями',
        'вентфасад', 'вентфасада', 'вентфасадом', 'вентфасаде',
        'навесные панели', 'навесных панелей', 'навесными панелями',
        'навесной фасад', 'навесного фасада', 'навесные фасады',
        # ===== ДЕРЕВО =====
        'деревянные панели', 'деревянных панелей', 'деревянными панелями',
        'деревянная облицовка', 'деревянной облицовки', 'деревянную облицовку',
        'древесина', 'древесины', 'древесиной', 'древесине',
        'шпонированный', 'шпонированная', 'шпонированные',
        # ===== СТЕКЛО =====
        'стеклянные панели', 'стеклянных панелей', 'стеклянными панелями',
        'стеклофибробетон', 'стеклофибробетона', 'стеклофибробетоном',
        'стеклофибробетонные панели', 'стеклофибробетонных панелей',
        'триплекс', 'триплекса', 'триплексом',
        # ===== ПОЛИМЕРЫ =====
        'полимерный', 'полимерная', 'полимерное', 'полимерные',
        'полимерные панели', 'полимерных панелей', 'полимерными панелями',
        'пластика', 'виниловый', 'виниловая', 'виниловые', 'винилового',
        'виниловый сайдинг', 'металлический сайдинг',
        # ===== КРОВЛЯ И ДРУГИЕ =====
        'кровля', 'кровли', 'кровлей', 'кровле',
        'металлочерепица', 'металлочерепицы', 'металлочерепицей',
        'гибкая черепица', 'гибкой черепицы', 'гибкую черепицу',
        'керамическая черепица', 'керамической черепицы',
        'цементно-песчаная черепица', 'цементно-песчаной черепицы',
        'профнастил', 'профнастила', 'профнастилом',
        'фальцевая кровля', 'фальцевой кровли', 'фальцевую кровлю',
        'терраццо', 'терраццо плитка', 'терраццо панели',
        'армированный бетон', 'армированного бетона',
        'газобетон', 'газобетона', 'газобетоном',
        'пенобетон', 'пенобетона', 'пенобетоном',
        'керамзитобетон', 'керамзитобетона', 'керамзитобетоном',
        # ===== ХАРАКТЕРИСТИКИ =====
        'гладкий фасад', 'гладкого фасада', 'гладкие фасады',
        'римский фасад', 'римского фасада', 'римские фасады',
        # ===== АРХИТЕКТУРНАЯ ПОДСТВЕТКА =====
        'архитектурная подсветка', 'архитектурной подсветки', 
        'архитектурную подсветку', 'архитектурной подсветкой', 
        'архитектурные подсветки', 'архитектурных подсветок', 
        'архитектурным подсветкам', 'архитектурная светодиодная подсветка', 
        'подсветка архитектурная', 'декоративное освещение зданий', 
        'декоративного освещения зданий', 'декоративному освещению зданий', 
        'декоративным освещением зданий', 'декоративная подсветка зданий', 
        'декоративное освещение здания', 'декоративная подсветка здания', 
        'освещение зданий декоративное', 'декор зданий светом', 
        'декоративное уличное освещение зданий', 
        'контурная подсветка', 'контурной подсветки', 'контурную подсветку', 
        'контурной подсветкой', 'контурные подсветки', 'контурных подсветок', 
        'контурное освещение', 'подсветка по контуру здания',
        # ===== ДОПОЛНИТЕЛЬНЫЕ ФРАЗЫ =====
        'термоизоляцией', 'теплоизоляцией',
        'утепление фасада', 'утепления фасада', 'утеплением фасада',
        'вентилируемый фасад', 'вентилируемого фасада', 'вентилируемым фасадом',
        'невентилируемый фасад', 'невентилируемого фасада',
        'дождевой экран', 'дождевого экрана', 'дождевым экраном',
        'базальтовый', 'базальтовая', 'базальтовые',
        'стекловата', 'стекловаты', 'стекловатой',
        'пенополистирол', 'пенополистирола', 'пенополистиролом',
        'экструдированный пенополистирол', 'экструдированного пенополистирола',
    ]
    
    # Ищем предложения с ключевыми словами
    facade_info = extract_sentences_with_keywords(text, facade_keywords, max_sentences=20)
    
    info['Материалы фасада'] = facade_info
    
    # Применяем пост-обработку
    info['Материалы фасада'] = post_process_text(info['Материалы фасада'], facade_keywords, max_sentences=20)
    
    # ============ КОНСТРУКЦИИ ============
    
    info['Несущие конструкции (пан/мон)'] = smart_extract([
        r'Несущие конструкции[:]\s*([^.!?]{0,100})',
        r'(Монолит|Монолитный|Панель|Панельный|Кирпич|Кирпичный)'
    ])
    
    # ============ БЮРО ============
    
    # Расширенный список ключевых слов для бюро (все возможные формы)
    bureau_keywords = [
        # Основные термины
        'архитектурное бюро', 'архитектурного бюро', 'архитектурным бюро',
        'архитектор', 'архитектора', 'архитекторов', 'архитекторы',
        'бюро', 'проектное бюро', 'проектировщик',
        'концепция разработана', 'разработана концепция',
        'проект разработан', 'разработан проект',
        'дизайн-проект', 'дизайн проекта',
        'автор проекта', 'авторы проекта',
        # Благоустройство
        'благоустройство разработано', 'разработано благоустройство',
        'ландшафтный дизайн', 'ландшафтного дизайна',
        'дизайн благоустройства',
        # Составные с названиями бюро
        'бюро разработало', 'бюро спроектировало',
        'архитектурная мастерская', 'архитектурная студия',
    ]
    
    # Ищем ВСЕ предложения с ключевыми словами для архитектурного бюро
    bureau_info = extract_sentences_with_keywords(text, bureau_keywords, max_sentences=10)
    
    # Если ничего не нашли - пробуем найти контекст вокруг ключевых слов
    if not bureau_info:
        for keyword in bureau_keywords:
            if keyword_in_text(keyword, text.lower()):
                idx = find_keyword_in_text(keyword, text.lower())
                start = max(0, idx - 80)
                end = min(len(text), idx + len(keyword) + 150)
                context = text[start:end].strip()
                if context and len(context) > 10:
                    bureau_info = context
                    break
    
    info['Архитектурное бюро'] = bureau_info

    # Применяем пост-обработку
    info['Архитектурное бюро'] = post_process_text(info['Архитектурное бюро'], bureau_keywords, max_sentences=15)
    
    # ============ БЮРО БЛАГОУСТРОЙСТВА ============
    
    # Расширенный список ключевых слов для бюро благоустройства
    landscape_bureau_keywords = [
        'благоустройство разработано', 'разработано благоустройство',
        'дизайн благоустройства', 'бюро благоустройства',
        'ландшафтное бюро', 'ландшафтная мастерская',
        'концепция благоустройства', 'озеленение разработано',
    ]
    
    # Ищем предложения с ключевыми словами для благоустройства
    landscape_info = extract_sentences_with_keywords(text, landscape_bureau_keywords, max_sentences=8)
    
    # Если ничего не нашли - пробуем найти контекст
    if not landscape_info:
        for keyword in landscape_bureau_keywords:
            if keyword_in_text(keyword, text.lower()):
                idx = find_keyword_in_text(keyword, text.lower())
                start = max(0, idx - 80)
                end = min(len(text), idx + len(keyword) + 150)
                context = text[start:end].strip()
                if context and len(context) > 10:
                    landscape_info = context
                    break
    
    info['Бюро разработавшее благоустройство'] = landscape_info
    
    # ============ БЮРО ДИЗАЙНА ЛОББИ ============
    
    # Расширенный список ключевых слов для бюро дизайна лобби
    lobby_bureau_keywords = [
        'дизайн вестибюля', 'бюро дизайна лобби', 'дизайн-проект лобби',
        'дизайн входной группы', 'дизайн общественных зон',
    ]
    
    # Ищем предложения с ключевыми словами для лобби
    lobby_info = extract_sentences_with_keywords(text, lobby_bureau_keywords, max_sentences=6)
    
    # Если ничего не нашли - пробуем найти контекст
    if not lobby_info:
        for keyword in lobby_bureau_keywords:
            if keyword_in_text(keyword, text.lower()):
                idx = find_keyword_in_text(keyword, text.lower())
                start = max(0, idx - 80)
                end = min(len(text), idx + len(keyword) + 150)
                context = text[start:end].strip()
                if context and len(context) > 10:
                    lobby_info = context
                    break
    
    info['Бюро дизайна лобби'] = lobby_info
    
    # ============ ПЛАНИРОВКИ ============
    
    # Расширенный список ключевых слов для планировок (все возможные формы)
    planning_keywords = [
        # Типы планировок
        'планировка', 'планировки', 'планировку', 'планировкой', 'планировке',
        'планировочные решения', 'планировочное решение', 'типы планировок',
        'варианты планировок', 'планировочные', 'планировочная',
        'евро-планировки', 'европланировки', 'евро планировки',
        'классические планировки', 'классическая планировка',
        'свободная планировка', 'открытая планировка',
        # Спальни и комнаты
        'мастер-спальня', 'мастер спальня', 'мастер-блок',
        'спальня с гардеробной', 'спальня с санузлом',
        'спальня с выходом на террасу', 'отдельная мастер-спальня',
        'две мастер', '2 мастер', 'несколько мастер',
        'проходные комнаты', 'проходная комната',
        'рабочие кабинеты', 'рабочий кабинет', 'кабинет',
        'квартиры с кабинетами', 'квартира с кабинетом',
        'просторные квартиры', 'просторная квартира',
        # Кухни
        'кухни-ниши', 'кухня-ниша', 'ниша под кухню',
        'кухни-гостинные', 'кухня-гостинная',
        'гостиная-столовая', 'кухни-столовые', 'кухня-столовая',
        'сквозная кухня', 'сквозные кухни',
        # Гардеробные
        'гардеробная', 'гардеробные', 'гардеробная комната',
        'встроенная гардеробная', 'отдельная гардеробная',
        'гардероб в спальне', 'гардеробная при входе',
        'ниша под гардероб', 'ниши для шкафов',
        'сквозная гардеробная', 'сквозные гардеробные',
        'окно в гардеробной', 'гардеробная с окном',
        'сквозные с/у и гардеробные',
        # Кладовые
        'кладовые', 'кладовка', 'кладовое помещение',
        'кладовая комната', 'встроенная кладовка',
        'кладовка при входе', 'ниша под кладовку',
        'кладовые на кухне', 'кладовые в зоне кухни',
        'кладовки на кухне', 'келлер', 'келлеры',
        # Санузлы
        'санузел', 'санузлы', 'дополнительный санузел',
        'доп. санузел', '2 санузла', 'два санузла',
        'две ванные комнаты', 'санузел в спальне',
        'гостевой санузел', 'гостевой с/у',
        'отдельный санузел', 'квартиры с 2 санузлами',
        'до 3 санузлов', 'просторный санузел с душевой',
        'санузел с ванной', 'окно в ванной',
        'раздельные с/у', 'раздельный с/у',
        'сквозной с/у', 'сквозные с/у',
        # Окна и стороны света
        'окна на 2 стороны', 'окна на 3 стороны',
        'окна на две стороны', 'окна на три стороны',
        'угловая квартира', 'угловые планировки',
        'панорамные окна', 'панорамное остекление',
        'окна во всю стену', 'французские окна',
        'окна в ванной', 'окно в ванной',
        'квартиры на две стороны света',
        'квартиры на три стороны света',
        'квартиры на 2 стороны света',
        'квартиры на 3 стороны света',
        'квартиры с панорамным остеклением',
        # Террасы и летние помещения
        'терраса', 'с террасой', 'терраса в квартире',
        'выход на террасу', 'частная терраса',
        'открытая терраса', 'видовая терраса', 'террас'
        'с террасами', 'квартиры с патио', 'патио',
        'палисадник', 'квартиры с палисадником',
        'планировки с несколькими летними помещениями',
        'планировки с несколькими лоджиями',
        'планировки с несколькими лоджиями и балконами',
        'летние помещения', 'лоджия', 'лоджии', 'балкон', 'балконы',
        # Двухуровневые
        'двухуровневые', 'двухуровневая', 'двух-уровневые',
        'duplex', 'дюплекс', 'квартиры с двумя уровнями',
        'второй свет', 'со вторым светом', 'антресоль',
        'квартиры с антресолями', 'антресо',
        'без межэтажного перекрытия', 'двух-этаж',
        'двух-этажные', 'возможность планировки второго уровня',
        # Особые форматы
        'пентхаус', 'пнтх', 'сити-хаус', 'таунхаус',
        'лофт', 'редкие форматы', 'неправильных форм',
        'распашонка', 'распашон', 'с отдельным входом',
        'отдельный вход', 'с улицы', 'вход с улицы',
        'с двумя входами', 'возможность объединения',
        'возможность объеди', 'круговые планировки',
        'круговая планировка', 'круговые квартиры',
        'урбан-виллы', 'урбан-вилла',
        'квартиры с возможностью объединения',
        'возможность объединения квартир',
        'объединение квартир', 'видовые квартиры',
        'с высокими потолками', 'потолки', 'потолок'
        # Зонирование и перепланировка
        'зонирование', 'разделение на зоны',
        'зонирование пространства',
        'возможность перепланировки',
        'свободная планировка с возможностью перепланировки',
        'перепланировка', 'переплани',
        # Другие элементы
        'эркеры', 'зона для камина', 'биокамин',
        'постирочная', 'прачечная', 'место под камин',
        'сквозные с/у и гардеробные', 'сквозная гардеробная',
        # Составные с квартирами
        'квартиры с', 'квартира с', 'квартиры на',
        'квартира на', 'планировка квартир',
        'планировка квартиры', 'типы квартир'
    ]
    
    # Ищем предложения с ключевыми словами
    planning_info = extract_sentences_with_keywords(text, planning_keywords, max_sentences=15)
    
    # Если ничего не нашли - пробуем найти контекст вокруг ключевых слов
    if not planning_info:
        for keyword in planning_keywords:
            if keyword_in_text(keyword, text.lower()):
                idx = find_keyword_in_text(keyword, text.lower())
                start = max(0, idx - 60)
                end = min(len(text), idx + len(keyword) + 120)
                context = text[start:end].strip()
                if context and len(context) > 10:
                    planning_info = context
                    break
    
    info['Планировка квартир'] = planning_info

    # Пост-обработка
    info['Планировка квартир'] = post_process_text(info['Планировка квартир'], planning_keywords, max_sentences=20)
    
    # ============ УНИКАЛЬНЫЕ ФОРМАТЫ КВАРТИР ============
    
    # Расширенный список ключевых слов для уникальных форматов
    unique_formats_keywords = [
        'пентхаус', 'пнтх', 'сити-хаус', 'ситихаус',
        'таунхаус', 'лофт', 'дуплекс', 'дюплекс',
        'двухуровневые', 'двухуровневая', 'двух-уровневые',
        'второй свет', 'со вторым светом', 'антресоль',
        'терраса', 'с террасой', 'патио',
        'распашонка', 'распашон', 'урбан-виллы', 'урбан-вилла',
        'круговые планировки', 'круговая планировка',
        'видовые квартиры', 'с отдельным входом',
        'отдельный вход', 'вход с улицы',
        'вид на воду', 'видом на воду', 'мастер-спальн',
        'гардеробн', 'с гардеробной', 'с мастер-спальней',
    ]
    
    # Ищем предложения с ключевыми словами для уникальных форматов
    unique_formats_info = extract_sentences_with_keywords(text, unique_formats_keywords, max_sentences=8)
    
    # Если ничего не нашли - пробуем найти контекст
    if not unique_formats_info:
        found_formats = []
        for keyword in unique_formats_keywords:
            if keyword_in_text(keyword, text.lower()):
                idx = find_keyword_in_text(keyword, text.lower())
                start = max(0, idx - 40)
                end = min(len(text), idx + len(keyword) + 60)
                context = text[start:end].strip()
                if context and len(context) > 10:
                    found_formats.append(context)
                    if len(found_formats) >= 5:
                        break
        
        if found_formats:
            unique_formats_info = '. '.join(found_formats) + '.'
    
    info['Наличие уникальных форматов квартир'] = unique_formats_info

    # Применяем пост-обработку
    info['Наличие уникальных форматов квартир'] = post_process_text(
        info['Наличие уникальных форматов квартир'], 
        unique_formats_keywords, 
        max_sentences=15
    )
    
    # ============ ВЫСОТА ПОТОЛКОВ ============
    
    # Расширенный список ключевых слов для высоты потолков (все возможные формы)
    ceiling_keywords = [
        # Основные термины (все падежи)
        'высота потолков', 'высоты потолков', 'высотой потолков', 'высоте потолков',
        'высоту потолков', 'высота потолка', 'высоты потолка', 'высотой потолка',
        'высоте потолка', 'высоту потолка', 'высокими потолками', 'высокие потолки',
        'потолки', 'потолков', 'потолкам', 'потолками', 'потолках',
        'потолок', 'потолка', 'потолку', 'потолком', 'потолке',
        'высота помещения', 'высотой помещения',
        
        # Связанные термины
        'увеличенная высота', 'повышенная высота',
        'стандартная высота', 'типовая высота',
        'высокие потолки', 'низкие потолки',
        'высота в чистоте', 'межэтажная высота',
        'первый этаж', 'последний этаж', 'верхний этаж',
    ]
    
    # Ищем предложения с ключевыми словами
    ceiling_info = extract_sentences_with_keywords(text, ceiling_keywords, max_sentences=15)
    
    info['Высота потолков, м (все варианты - типовой и уникальные)'] = ceiling_info

    # Применяем пост-обработку
    info['Высота потолков, м (все варианты - типовой и уникальные)'] = post_process_text(
        info['Высота потолков, м (все варианты - типовой и уникальные)'], 
        ceiling_keywords, 
        max_sentences=15
    )

    # ============ ОТДЕЛКА ============
    
    # Список ключевых слов для отделки (все возможные формы, включая слипшиеся)
    finish_search_keywords = [
        # Основные термины (все падежи, включая слипшиеся)
        'отделк', 'ремонт',
        # Типы отделки (все падежи, включая слипшиеся варианты)
        'чистовая', 'предчистовая', 'подчистовая', 'черновая',
        'чистовой', 'предчистовой', 'подчистовой', 'черновой',
        'чистовым', 'предчистовым', 'подчистовым', 'черновым',
        'чистового', 'предчистового', 'подчистового', 'чернового',
        'whitebox', 'white box', 'wb',
        'белая коробк', 'уайт бокс',
        'под ключ', 'финишн', 'евро',
        # Работы по отделке (все падежи, включая слипшиеся)
        'стяжк', 'шумоизоляц', 'звукоизоляц', 'гидроизоляц',
        'штукатур', 'шпаклев', 'покраск', 'обои', 'обой',
        'плитк', 'ламин', 'паркет',
        'потолок', 'потолки', 'потолков',
        'двери', 'дверь', 'двер',
        'отопл', 'радиатор', 'батаре',
        'электромонтаж', 'электрик', 'розетк', 'выключател',
        # Состояние отделки
        'без отделк', 'без ремонт', 'без ремонта',
        'с отделк', 'с ремонт',
        'возможна отделк', 'возможен ремонт',
        'предусмотрена отделк', 'предусмотрен ремонт',
        'выполнена отделк', 'выполнен ремонт',
        'входит в стоим', 'включена в стоим',
        'дизайнер', 'отделка не входит', 'отделка не включена',
        # Дополнительные фразы
        'напольное покрыти', 'подготовк', 'выравниван',
        'монтаж', 'установк', 'укладк',
        'санузел', 'ванной', 'ванная',
        'кухня', 'гостиная', 'спальня',
        'комнат', 'помещен',
    ]

    # Ищем ВСЕ предложения с отделкой
    finish_info = extract_sentences_with_keywords(text, finish_search_keywords, max_sentences=20)

    # Если ничего не нашли - пробуем найти контекст вокруг ключевых слов
    if not finish_info:
        for keyword in finish_info:
            if keyword_in_text(keyword, text.lower()):
                idx = find_keyword_in_text(keyword, text.lower())
                start = max(0, idx - 60)
                end = min(len(text), idx + len(keyword) + 120)
                context = text[start:end].strip()
                if context and len(context) > 10:
                    noise_info = context
                    break
    
    # Сохраняем все найденные предложения в поле "Наличие отделки"
    info['Наличие отделки'] = clean_extracted_text(finish_info, field_name='Наличие отделки')
    # info['Наличие отделки'] = finish_info

    # Применяем пост-обработку
    info['Наличие отделки'] = post_process_text(info['Наличие отделки'], finish_search_keywords, max_sentences=20)
    
    # ============ МЕБЛИРОВКА ============
    
    # Расширенный список ключевых слов для меблировки (все возможные формы)
    furniture_keywords = [
        # Основные термины (все падежи)
        'меблировка', 'меблировки', 'меблировкой', 'меблировку',
        'мебель', 'мебели', 'мебелью', 'мебельный', 'мебельная',
        'меблированный', 'меблированная', 'меблированное', 'меблированные',
        'обстановка', 'обстановки', 'обстановкой',
        # Комплектация
        'полная меблировка', 'полной меблировки',
        'комплексная меблировка', 'комплексной меблировки',
        'частичная меблировка', 'частичной меблировки',
        'готовая меблировка', 'готовой меблировки',
        'меблировка под ключ', 'меблировка под ключом',
        'с мебелью', 'с мебелью', 'с меблировкой',
        'без мебели', 'без меблировки',
        # Кухонная мебель
        'кухонная мебель', 'кухонной мебели', 'кухонную мебель',
        'кухонный гарнитур', 'кухонного гарнитура',
        'мебель на кухню', 'мебель для кухни',
        'кухня с мебелью', 'кухня меблирована',
        # Комнаты
        'мебель в спальню', 'мебель для спальни',
        'мебель в гостиную', 'мебель для гостиной',
        'спальня с мебелью', 'гостиная с мебелью',
        # Возможность заказа
        'возможность заказа мебели', 'можно заказать мебель',
        'предусмотрена возможность меблировки',
        'индивидуальный заказ мебели', 'заказ мебели',
        'мебель на заказ', 'мебель по индивидуальному заказу',
        # Включение в стоимость
        'мебель входит', 'мебель включена',
        'мебель входит в стоимость', 'мебель включена в стоимость',
        'меблировка входит', 'меблировка включена',
        'стоимость мебели', 'цена мебели',
        # Дополнительные фразы
        'меблированные квартиры', 'меблированная квартира',
        'квартира с мебелью', 'квартиры с мебелью',
        'продается с мебелью', 'сдается с мебелью',
        'заселиться и наслаждаться', 'готово к заселению',
        'мебельная комплектация', 'комплектация мебелью',
        'полностью меблирована', 'полностью меблированная',
        'частично меблирована', 'частично меблированная',
    ]
    
    # Ищем предложения с ключевыми словами
    furniture_info = extract_sentences_with_keywords(text, furniture_keywords, max_sentences=12)
    
    # Если ничего не нашли - пробуем найти контекст вокруг ключевых слов
    if not furniture_info:
        for keyword in furniture_keywords:
            if keyword_in_text(keyword, text.lower()):
                idx = find_keyword_in_text(keyword, text.lower())
                start = max(0, idx - 60)
                end = min(len(text), idx + len(keyword) + 120)
                context = text[start:end].strip()
                if context and len(context) > 10:
                    furniture_info = context
                    break
    
    info['Наличие меблировки'] = furniture_info

    # Применяем пост-обработку
    info['Наличие меблировки'] = post_process_text(info['Наличие меблировки'], furniture_keywords, max_sentences=15)
    
    # ============ ШУМОИЗОЛЯЦИЯ ============
    
    # Расширенный список ключевых слов для шумоизоляции (все возможные формы)
    noise_keywords = [
        # Основные термины (все падежи)
        'шумоизоляция', 'шумоизоляции', 'шумоизоляцией', 'шумоизоляцию',
        'звукоизоляция', 'звукоизоляции', 'звукоизоляцией', 'звукоизоляцию',
        'шумопоглощение', 'шумопоглощения', 'шумопоглощением',
        'шумозащита', 'шумозащиты', 'шумозащитой', 'шумозащиту',
        'звукопоглощение', 'звукопоглощения', 'шумоизо',
        'акустическая изоляция', 'акустической изоляции',
        # Материалы (все падежи)
        'минвата', 'минваты', 'минватой',
        'минеральная вата', 'минеральной ваты', 'минеральную вату',
        'звукопоглощающий', 'звукопоглощающего', 'звукопоглощающему',
        'звукопоглощающие', 'звукопоглощающих',
        'шумопоглощающий', 'шумопоглощающего', 'шумопоглощающие',
        'звукоизоляционный', 'звукоизоляционного', 'звукоизоляционные',
        'шумоизоляционный', 'шумоизоляционного', 'шумоизоляционные',
        # Конструкции (все падежи)
        'межквартирные стены', 'межквартирных стен', 'межквартирным стенам',
        'межквартирные перегородки', 'межквартирных перегородок',
        'межэтажные перекрытия', 'межэтажных перекрытий',
        'стяжка с шумоизоляцией', 'стяжки с шумоизоляцией',
        'стяжка с звукоизоляцией', 'стяжки с звукоизоляцией',
        'плавающая стяжка', 'плавающей стяжки',
        'стяжка с слоем шумоизоляции', 'стяжка со слоем звукоизоляции',
        'слой шумоизоляции', 'слой звукоизоляции',
        # Характеристики (все падежи)
        'улучшенная шумоизоляция', 'улучшенной шумоизоляции',
        'повышенная шумоизоляция', 'повышенной шумоизоляции',
        'дополнительная шумоизоляция', 'дополнительной шумоизоляции',
        'комплексная шумоизоляция', 'комплексной шумоизоляции',
        'усиленная шумоизоляция', 'усиленной шумоизоляции',
        # Конструкции с предлогами
        'шумоизоляция стен', 'шумоизоляция пола', 'шумоизоляция потолка',
        'шумоизоляция перекрытий', 'шумоизоляция перегородок',
        'звукоизоляция стен', 'звукоизоляция пола', 'звукоизоляция потолка',
        'звукоизоляция перекрытий', 'звукоизоляция перегородок',
        'шумоизоляция в полу', 'шумоизоляция в стенах', 'шумоизоляция в потолке',
        'звукоизоляция в полу', 'звукоизоляция в стенах', 'звукоизоляция в потолке',
        # Формулировки
        'шумоизоляция выполнена', 'шумоизоляция предусмотрена',
        'шумоизоляция сделана', 'шумоизоляция установлена',
        'звукоизоляция выполнена', 'звукоизоляция предусмотрена',
        'предусмотрена шумоизоляция', 'предусмотрена звукоизоляция',
        'выполнена шумоизоляция', 'выполнена звукоизоляция',
        'шумозащита квартир', 'шумозащита помещения',
        'акустический комфорт', 'звуковой комфорт',
        'защита от шума', 'защита от внешнего шума',
        'звукопоглощающие материалы', 'шумопоглощающие материалы',
    ]
    
    # Ищем предложения с ключевыми словами
    noise_info = extract_sentences_with_keywords(text, noise_keywords, max_sentences=10)
    
    # Если ничего не нашли - пробуем найти контекст вокруг ключевых слов
    if not noise_info:
        for keyword in noise_keywords:
            if keyword_in_text(keyword, text.lower()):
                idx = find_keyword_in_text(keyword, text.lower())
                start = max(0, idx - 60)
                end = min(len(text), idx + len(keyword) + 120)
                context = text[start:end].strip()
                if context and len(context) > 10:
                    noise_info = context
                    break
    
    info['Шумоизоляция (перечислить где)'] = noise_info

    # Применяем пост-обработку
    info['Шумоизоляция (перечислить где)'] = post_process_text(
        info['Шумоизоляция (перечислить где)'], 
        noise_keywords, 
        max_sentences=15
    )
    
    # ============ ЛЕТНИЕ ПОМЕЩЕНИЯ ============
    
    summer_rooms = {
        'Фр. балкон': [
            'французский балкон', 'французские балконы', 'фр. балкон'],
        'Балконы': [
            'балкон', 'балконы', 'открытые балконы', 'открытый балкон', 
            'закрытые балконы', 'закрытый балкон', 'стеклянные балконы', 'застекленные балконы'
        ],
        'Лоджии': ['лоджия', 'лоджии'],
        'Террасы': ['терраса', 'террасы'],
        'Патио': ['патио']
    }
    
    found_summer = []
    for room, keywords in summer_rooms.items():
        for keyword in keywords:
            if keyword_in_text(keyword, text.lower()):
                found_summer.append(room)
                break
    
    info['Летние помещения'] = '; '.join(found_summer) if found_summer else ""
    
    # ============ ОКНА ============
    
    # Расширенный список ключевых слов для окон
    windows_keywords = [
        # Окна (все падежи)
        'окна', 'окон', 'окнам', 'окнами', 'окнах',
        'окно', 'окну', 'окном', 'окне',
        'остекление', 'остекления', 'остеклением', 'остеклении',
        'остеклен', 'застеклен',
        '[окна', 'окна]', '[остекление', 'остекление]',
        # Материалы профиля
        'ПВХ', 'пвх', 'ПВХ-профиль', 'пвх-профиль', 'пластиковый',
        'пластиковые окна', 'пластик', 'пластиковое окно',
        'алюминий', 'алюминиевый', 'алюминиевые окна', 'алюминиевое остекление',
        'алюминиевый профиль', 'алюминиевого профиля',
        'дерево', 'деревянный', 'деревянные окна', 'деревянное окно',
        'древесина', 'деревянный профиль', 'деревянного профиля',
        'дерево-алюминий', 'деревоалюминиевый', 'дерево-алюминиевые окна',
        'комбинированный', 'комбинированные окна',
        'сталь', 'стальной', 'стальные окна',
        # Камерность профиля
        'двухкамерный', 'двухкамерного', 'двухкамерному', 'двухкамерным',
        'двухкамерные', 'двухкамерных', '2-камерный', '2-камерные',
        'трёхкамерный', 'трехкамерный', 'трёхкамерного', 'трехкамерного',
        'трёхкамерные', 'трехкамерные', '3-камерный', '3-камерные',
        'пятикамерный', 'пятикамерного', 'пятикамерные', '5-камерный',
        'шестикамерный', 'шестикамерного', 'шестикамерные', '6-камерный',
        'многокамерный', 'многокамерные', 'многокамерного',
        'количество камер', 'камерность профиля',
        # Стеклопакеты (все падежи)
        'стеклопакет', 'стеклопакета', 'стеклопакетов', 'стеклопакеты',
        'стеклопакетами', 'стеклопакетах',
        'двухкамерный стеклопакет', 'двухкамерные стеклопакеты',
        'трехкамерный стеклопакет', 'трехкамерные стеклопакеты',
        'однокамерный стеклопакет', 'однокамерные стеклопакеты',
        'энергосберегающий стеклопакет', 'энергосберегающие стеклопакеты',
        'теплосберегающий стеклопакет', 'теплосберегающие стеклопакеты',
        'мультифункциональный стеклопакет', 'мультифункциональные стеклопакеты',
        'стекло', 'стекла', 'стекол', 'стеклами',
        'стекло с покрытием', 'стекла с покрытием',
        # Стекло и покрытия
        'энергосберегающее стекло', 'энергосберегающего стекла',
        'энергосберегающее покрытие', 'энергосберегающие покрытия',
        'теплосберегающее стекло', 'теплосберегающего стекла',
        'теплосберегающее покрытие', 'теплосберегающие покрытия',
        'мультифункциональное стекло', 'мультифункционального стекла',
        'мультифункциональное покрытие', 'мультифункциональные покрытия',
        'солнцезащитное стекло', 'солнцезащитного стекла',
        'солнцезащитное покрытие', 'солнцезащитные покрытия',
        'зеркальное стекло', 'зеркального стекла',
        'тонированное стекло', 'тонированного стекла',
        'закаленное стекло', 'закаленного стекла',
        'триплекс', 'триплекса', 'ламинированное стекло',
        'i-стекло', 'i-покрытие', 'K-стекло', 'K-покрытие',
        'напыление', 'напыления', 'напылением',
        # Теплоизоляция и звукоизоляция
        'сохраняет тепло', 'сохранение тепла', 'теплоизоляция',
        'теплозащита', 'теплозащитные', 'теплоэффективный',
        'энергоэффективный', 'энергоэффективное', 'энергоэффективность',
        'звукоизоляция', 'звукоизоляционные', 'шумозащита',
        'шумопоглощение', 'шумозащитные окна', 'тихие окна',
        # Конструкции окон
        'раздвижные окна', 'раздвижное остекление',
        'поворотно-откидные', 'поворотно-откидное',
        'глухое окно', 'глухие окна',
        'створка', 'створки', 'створок', 'створками',
        'фрамуга', 'фрамуги', 'фрамуг',
        'импост', 'импоста', 'импостов',
        # Дополнительные термины
        'профиль', 'профиля', 'профилей', 'профили',
        'оконная система', 'оконные системы',
        'оконный блок', 'оконные блоки',
        'оконная рама', 'оконные рамы',
        'подоконник', 'подоконника', 'подоконников', 'подоконники',
        'оконный откос', 'оконные откосы',
        'москитная сетка', 'москитные сетки',
        'жалюзи', 'жалюзийные решетки',
        'вентиляционный клапан', 'вентиляционные клапаны',
        'микропроветривание', 'микропроветривания',
        # Типы окон
        'панорамные окна', 'панорамное остекление',
        'французские окна', 'французское остекление',
        'витражное остекление', 'витражные окна',
        'мансардные окна', 'мансардное остекление',
        'эркерные окна', 'эркерное остекление'
    ]
    
    # Ищем предложения с ключевыми словами
    windows_info = extract_sentences_with_keywords(text, windows_keywords, max_sentences=12)
    
    # Если ничего не нашли - пробуем найти контекст вокруг ключевых слов
    if not windows_info:
        for keyword in windows_keywords:
            if keyword_in_text(keyword, text.lower()):
                idx = find_keyword_in_text(keyword, text.lower())
                start = max(0, idx - 60)
                end = min(len(text), idx + len(keyword) + 120)
                context = text[start:end].strip()
                if context and len(context) > 10:
                    windows_info = context
                    break
    
    info['Окна'] = windows_info

    # Применяем пост-обработку
    info['Окна'] = post_process_text(
        info['Окна'], 
        windows_keywords, 
        max_sentences=15
    )

    # ============ ТИПЫ ОКОН (по размерам и форме) ============
    
    # Расширенный список ключевых слов для типов окон по размерам и форме
    window_types_keywords = [
        # Стандартные окна (все падежи)
        'стандартные окна', 'стандартных окон', 'стандартным окнам',
        'стандартными окнами', 'стандартных окнах',
        'стандартное окно', 'стандартного окна', 'стандартному окну',
        'стандартным окном', 'стандартном окне',
        'типовые окна', 'типовых окон', 'типовое окно',
        'обычные окна', 'обычных окон', 'обычное окно',
        # Увеличенные окна (все падежи)
        'увеличенные окна', 'увеличенных окон', 'увеличенным окнам',
        'увеличенными окнами', 'увеличенных окнах',
        'увеличенное окно', 'увеличенного окна', 'увеличенному окну',
        'увеличенным окном', 'увеличенном окне',
        'большие окна', 'больших окон', 'большое окно',
        'крупные окна', 'крупных окон', 'крупное окно',
        'широкие окна', 'широких окон', 'широкое окно',
        'высокие окна', 'высоких окон', 'высокое окно',
        'окна увеличенного размера', 'окна увеличенной площади',
        'окна с увеличенной высотой', 'окна с увеличенной шириной',
        # Панорамные окна (все падежи)
        'панорамные окна', 'панорамных окон', 'панорамным окнам',
        'панорамными окнами', 'панорамных окнах',
        'панорамное окно', 'панорамного окна', 'панорамному окну',
        'панорамным окном', 'панорамном окне',
        'панорамное остекление', 'панорамного остекления',
        'окна от пола до потолка', 'от пола до потолка',
        'полноформатные окна', 'полноформатное остекление',
        # Моллированные окна (все падежи)
        'моллированные окна', 'моллированных окон', 'моллированным окнам',
        'моллированными окнами', 'моллированных окнах',
        'моллированное окно', 'моллированного окна', 'моллированному окну',
        'моллированным окном', 'моллированном окне',
        'арочные окна', 'арочных окон', 'арочное окно',
        'арочное остекление', 'сводчатые окна',
        # Размеры окон
        'размер окон', 'размеры окон', 'габариты окон',
        'ширина окна', 'ширина окон', 'высота окна', 'высота окон',
        'окна размером', 'окна размерами', 'окна с размерами',
        'окна 1200x1500', 'окна 1500x1800', 'окна 1800x2000',
        'окна от 1200 до 1800', 'окна высотой', 'окна шириной',
        # Формы окон
        'прямоугольные окна', 'прямоугольных окон', 'прямоугольное окно',
        'квадратные окна', 'квадратных окон', 'квадратное окно',
        'круглые окна', 'круглых окон', 'круглое окно',
        'овальные окна', 'овальных окон', 'овальное окно',
        'треугольные окна', 'треугольных окон', 'треугольное окно',
        'трапециевидные окна', 'трапециевидных окон',
        'фигурные окна', 'фигурных окон', 'фигурное окно',
        'нестандартные окна', 'нестандартных окон', 'нестандартное окно',
        'нестандартной формы', 'нестандартных форм',
        # По расположению
        'угловые окна', 'угловых окон', 'угловое окно',
        'французские окна', 'французских окон', 'французское окно',
        'французское остекление', 'эркерные окна', 'эркерных окон',
        'эркерное окно', 'мансардные окна', 'мансардных окон',
        'мансардное окно', 'витражные окна', 'витражных окон',
        'витражное окно', 'витражное остекление',
        # По количеству створок
        'одностворчатые окна', 'одностворчатых окон', 'одностворчатое окно',
        'двустворчатые окна', 'двустворчатых окон', 'двустворчатое окно',
        'трёхстворчатые окна', 'трёхстворчатых окон', 'трёхстворчатое окно',
        'трёхстворчатое', 'трехстворчатые',
        'многостворчатые окна', 'многостворчатых окон',
        'количество створок', 'число створок',
        # По способу открывания
        'глухие окна', 'глухих окон', 'глухое окно',
        'открывающиеся окна', 'открывающихся окон', 'открывающееся окно',
        'поворотные окна', 'поворотных окон', 'поворотное окно',
        'поворотно-откидные окна', 'поворотно-откидных окон',
        'поворотно-откидное окно', 'раздвижные окна', 'раздвижных окон',
        'раздвижное окно', 'раздвижное остекление',
        'подъемные окна', 'подъемных окон', 'подъемное окно',
        'откидные окна', 'откидных окон', 'откидное окно',
        # По остеклению
        'сплошное остекление', 'сплошного остекления',
        'ленточное остекление', 'ленточного остекления',
        'панорамное остекление', 'непрерывное остекление',
        'витражное остекление', 'структурное остекление',
        'бескаркасное остекление', 'безрамное остекление',
        # Оконные проемы
        'оконный проем', 'оконные проемы', 'оконного проема',
        'большой оконный проем', 'широкий оконный проем',
        'высокий оконный проем', 'нестандартный проем',
        'ширина проема', 'высота проема',
        # Дополнительные термины
        'окна различного размера', 'окна разных размеров',
        'окна различной формы', 'окна разных форм',
        'индивидуальный размер', 'индивидуальные размеры',
        'индивидуальный проект', 'по индивидуальному проекту',
        'заказные окна', 'изготовление по размерам',
        'нестандартное остекление', 'индивидуальное остекление'
    ]
    
    # Ищем предложения с ключевыми словами
    window_types_info = extract_sentences_with_keywords(text, window_types_keywords, max_sentences=12)
    
    # Если ничего не нашли - пробуем найти контекст вокруг ключевых слов
    if not window_types_info:
        for keyword in window_types_keywords:
            if keyword_in_text(keyword, text.lower()):
                idx = find_keyword_in_text(keyword, text.lower())
                start = max(0, idx - 60)
                end = min(len(text), idx + len(keyword) + 120)
                context = text[start:end].strip()
                if context and len(context) > 10:
                    window_types_info = context
                    break
    
    info['Типы окон (станд., увелич., панорамное)'] = window_types_info

    # Применяем пост-обработку
    info['Типы окон (станд., увелич., панорамное)'] = post_process_text(
        info['Типы окон (станд., увелич., панорамное)'], 
        window_types_keywords, 
        max_sentences=15
    )

    # ============ ВЫСОТА ПОДОКОННИКА ============
    
    # Расширенный список ключевых слов для высоты подоконника (все возможные формы)
    windowsill_keywords = [
        # Основные термины (все падежи)
        'подоконник', 'подоконника', 'подоконнику', 'подоконником', 'подоконнике',
        'подоконники', 'подоконников', 'подоконникам', 'подоконниками', 'подоконниках',
        'высота подоконника', 'высоты подоконника', 'высотой подоконника', 'высоте подоконника',
        'высоту подоконника',
        # Связанные термины
        'низкий подоконник', 'низкие подоконники',
        'высокий подоконник', 'высокие подоконники',
        'широкий подоконник', 'широкие подоконники',
        'подоконная доска', 'подоконные доски',
        'подоконное пространство', 'подоконная зона',
        # Дополнительные фразы
        'высота от пола', 'уровень подоконника',
        'подоконник на высоте', 'подоконники на высоте',
        'стандартная высота подоконника',
        'увеличенная высота подоконника',
        'пониженный подоконник', 'повышенный подоконник',
    ]
    
    # Ищем предложения с ключевыми словами
    windowsill_info = extract_sentences_with_keywords(text, windowsill_keywords, max_sentences=10)

    info['Высота подоконника, м'] = windowsill_info

    # Применяем пост-обработку
    info['Высота подоконника, м'] = post_process_text(
        info['Высота подоконника, м'], 
        windowsill_keywords, 
        max_sentences=15
    )
    
    # ============ ДВЕРИ ============
    
    # Расширенный список ключевых слов для дверей (все возможные формы)
    doors_keywords = [
        # Основные термины (все падежи)
        'дверь', 'двери', 'дверям', 'дверями', 'дверях',
        'дверного', 'дверной', 'дверные', 'дверных', 'дверным',
        'дверца', 'дверцы', 'дверце',
        # Входные двери
        'входная дверь', 'входные двери', 'входной двери', 'входных дверей',
        'входную дверь', 'входной дверью', 'входной двере',
        'металлическая дверь', 'металлические двери', 'металлической двери',
        'стальная дверь', 'стальные двери', 'стальной двери',
        'деревянная дверь', 'деревянные двери', 'деревянной двери',
        'входной блок', 'входные блоки',
        # Квартирные двери
        'квартирная дверь', 'квартирные двери', 'квартирной двери',
        'квартирных дверей', 'квартирную дверь', 'квартирной дверью',
        'межкомнатная дверь', 'межкомнатные двери', 'межкомнатной двери',
        'межкомнатных дверей', 'межкомнатную дверь',
        # Материалы дверей
        'шпонированный', 'шпонированная',
        'филенка', 'филенки', 'филенчатый', 'филенчатая',
        'глухая дверь', 'глухие двери', 'остекленная дверь', 'остекленные двери',
        # Характеристики дверей
        'противопожарная дверь', 'противопожарные двери',
        'противовзломная', 'противовзломные', 'бронированная',
        # Высота дверей
        'высота двери', 'высоты двери', 'высотой двери', 'высоте двери',
        'высоту двери', 'высота дверного проема', 'высота дверного проёма',
        'высота проема', 'высота проёма', 'дверной проем', 'дверной проём',
        'габариты двери', 'размер двери', 'размеры двери',
        # Ширина дверей
        'ширина двери', 'ширины двери', 'ширину двери',
        # Дополнительные фразы
        'дверь в квартиру', 'двери в квартиру',
        'вход в квартиру', 'выход из квартиры',
        'дверной блок', 'дверные блоки',
        'дверное полотно', 'дверные полотна',
        'дверная коробка', 'дверные коробки',
        'дверной проём', 'дверной проем',
        'установка двери', 'монтаж двери',
        'комплектация двери', 'фурнитура двери',
    ]
    
    # Ищем предложения с ключевыми словами для квартирных дверей
    doors_info = extract_sentences_with_keywords(text, doors_keywords, max_sentences=12)
    
    # Если ничего не нашли - пробуем найти контекст вокруг ключевых слов
    if not doors_info:
        for keyword in doors_keywords:
            if keyword_in_text(keyword, text.lower()):
                idx = find_keyword_in_text(keyword, text.lower())
                start = max(0, idx - 60)
                end = min(len(text), idx + len(keyword) + 150)
                context = text[start:end].strip()
                if context and len(context) > 10:
                    # Проверяем, что это действительно про квартирные/входные двери
                    door_indicators = ['квартир', 'входн', 'металлическ', 'межкомнат']
                    is_door = any(ind in context.lower() for ind in door_indicators)
                    if is_door:
                        doors_info = context
                        break
    
    # Сохраняем информацию о дверях
    info['Квартирные двери (материал, марка)'] = doors_info

    # Применяем пост-обработку
    info['Квартирные двери (материал, марка)'] = post_process_text(
        info['Квартирные двери (материал, марка)'], 
        doors_keywords, 
        max_sentences=15
    )
    
    # ============ ВЫСОТА ДВЕРИ В КВАРТИРУ ============
    
    # Расширенный список ключевых слов для высоты двери
    door_height_keywords = [
        # Основные термины
        'высота двери', 'высоты двери', 'высотой двери', 'высоте двери',
        'высоту двери', 'высота дверного проема', 'высота дверного проёма',
        'высота проема', 'высоты проема', 'высотой проема',
        'высота проёма', 'высоты проёма', 'высотой проёма',
        'дверной проем', 'дверного проема', 'дверных проемов',
        'дверной проём', 'дверного проёма', 'дверных проёмов',
        'высота прохода', 'высотой прохода', 'высоты прохода',
        'высота дверного блока', 'высота дверной коробки',
        'высота входа', 'высота входного проема',
        # Дополнительные фразы
        'дверь высотой', 'двери высотой',
        'проем высотой', 'проёма высотой',
        'высота до', 'высота от пола',
    ]
    
    # Ищем предложения с ключевыми словами для высоты двери
    door_height_info = extract_sentences_with_keywords(text, door_height_keywords, max_sentences=8)
    
    info['Высота двери в квартиру, м'] = door_height_info
    
    # ============ ВЕНТИЛЯЦИЯ ============
    
    # Расширенный список ключевых слов для вентиляции
    ventilation_keywords = [
        # Вентиляция (все падежи)
        'вентиляция', 'вентиляции', 'вентиляцией', 'вентиляцию',
        'вентиляцион', 'вентилирова', 'вентилируе',
        '[вентиляция', 'вентиляция]',
        # Приток (все падежи)
        'приток', 'притока', 'притоком', 'притоке',
        'приточный', 'приточная', 'приточное', 'приточные', 'приточного',
        'приточной', 'приточных', 'приточным', 'приточную',
        'приточная вентиляция', 'приточная система',
        'приточный клапан', 'приточные клапаны', 'приточного клапана',
        'приток воздуха', 'приток свежего воздуха',
        # Вытяжка (все падежи)
        'вытяжка', 'вытяжки', 'вытяжкой', 'вытяжке',
        'вытяжной', 'вытяжная', 'вытяжное', 'вытяжные', 'вытяжного',
        'вытяжной вентиляция', 'вытяжная система',
        'вытяжной клапан', 'вытяжные клапаны',
        'вытяжка воздуха', 'естественная вытяжка',
        # Воздуховоды (все падежи)
        'воздуховод', 'воздуховода', 'воздуховодов', 'воздуховоды',
        'воздуховодами', 'воздуховодах',
        'вентиляционный канал', 'вентиляционные каналы',
        'вентканал', 'вентканалы', 'вентканалов',
        'шахта вентиляции', 'вентиляционная шахта',
        # Естественная вентиляция
        'естественная вентиляция', 'естественной вентиляции',
        'естественную вентиляцию', 'естественной вентиляцией',
        'естественное проветривание', 'проветривание',
        'окна для проветривания', 'форточка', 'форточки',
        # Механическая вентиляция
        'механическая вентиляция', 'механической вентиляции',
        'механическую вентиляцию', 'механической вентиляцией',
        'принудительная вентиляция', 'принудительной вентиляции',
        'с побуждением',
        # Приточно-вытяжная вентиляция
        'приточно-вытяжная', 'приточно вытяжная',
        'приточно-вытяжная вентиляция', 'приточно-вытяжной',
        'приточно-вытяжная система', 'система приточно-вытяжной вентиляции',
        # Системы вентиляции
        'система вентиляции', 'системы вентиляции', 'системе вентиляции',
        'вентиляционная система', 'вентиляционные системы',
        'центральная вентиляция', 'центральной вентиляции',
        'автономная вентиляция', 'автономной вентиляции',
        'индивидуальная вентиляция', 'индивидуальной вентиляции',
        # Оборудование
        'вентилятор', 'вентилятора', 'вентиляторов', 'вентиляторы',
        'вентиляторами', 'вентиляторах',
        'рекуператор', 'рекуператора', 'рекуператоров', 'рекуператоры',
        'рекуперацией', 'рекуперация',
        'приточная установка', 'приточные установки',
        'вытяжная установка', 'вытяжные установки',
        'бризер', 'бризера', 'бризеры',
        # Клапаны
        'клапан', 'клапана', 'клапанов', 'клапаны',
        'стенной клапан', 'стеновой клапан',
        'приточный клапан', 'вытяжной клапан',
        'вентиляционный клапан', 'клапан притока',
        # Фильтры вентиляции
        'фильтр вентиляции', 'фильтры вентиляции',
        'очистка воздуха', 'фильтрация воздуха',
        'очистки воздуха', 'форкамера', 'форкамер', 'форкамеры',
        # Дополнительные термины
        'воздухообмен', 'воздухообмена', 'воздухообменом',
        'кратность воздухообмена', 'воздушный режим',
        'свежий воздух', 'приток свежего воздуха',
        'отток воздуха', 'удаление воздуха',
        'вентиляционная решетка', 'вентиляционные решетки',
        'забор воздуха', 'выброс воздуха',
        'канальная вентиляция', 'бесканальная вентиляция',
        'квартирная вентиляция', 'вентиляция квартир',
        'вентиляция дома', 'вентиляция здания',
        'пассивная вентиляция', 'активная вентиляция',
        '[вентиляция]', 'вентиляция]',
        'вентшахта', 'вентшахты', 'вентшах',
        'дефлектор', 'дефлекторы', 'дефлекторов', 'дефлектора',
        'микропроветривание', 'микропроветривания'
    ]
    
    # Ищем предложения с ключевыми словами
    ventilation_info = extract_sentences_with_keywords(text, ventilation_keywords, max_sentences=12)
    
    # Если ничего не нашли - пробуем найти контекст вокруг ключевых слов
    if not ventilation_info:
        for keyword in ventilation_keywords:
            if keyword_in_text(keyword, text.lower()):
                idx = find_keyword_in_text(keyword, text.lower())
                start = max(0, idx - 60)
                end = min(len(text), idx + len(keyword) + 120)
                context = text[start:end].strip()
                if context and len(context) > 10:
                    ventilation_info = context
                    break
    
    info['Вентиляция'] = ventilation_info

    # Применяем пост-обработку
    info['Вентиляция'] = post_process_text(
        info['Вентиляция'], 
        ventilation_keywords, 
        max_sentences=15
    )
    
    # ============ КОНДИЦИОНИРОВАНИЕ ============
    
    # Расширенный список ключевых слов для кондиционирования
    conditioning_keywords = [
        # Кондиционирование (все падежи)
        'кондиционирование', 'кондиционирования', 'кондиционированием', 'кондиционированию',
        'кондиционирова', 'кондиционер',
        '[кондиционирование', 'кондиционирование]',
        # Кондиционеры (все падежи)
        'кондиционер', 'кондиционера', 'кондиционеров', 'кондиционеры',
        'кондиционерами', 'кондиционерах',
        'сплит-система', 'сплит-системы', 'сплит-систему', 'сплит-системой',
        'сплит система', 'сплит системы',
        'инверторный', 'инверторного', 'инверторному', 'инверторным',
        'инвертор', 'инвертора', 'инверторов',
        'мульти-сплит', 'мульти сплит', 'мультисплит',
        'настенный кондиционер', 'кассетный кондиционер',
        'канальный кондиционер', 'напольно-потолочный кондиционер',
        # Корзины для кондиционеров (все падежи)
        'корзина для кондиционера', 'корзины для кондиционеров',
        'корзина под кондиционер', 'корзины под кондиционеры',
        'металлическая корзина', 'декоративная корзина',
        'корзина на фасаде', 'корзины на фасаде',
        'корзина для наружного блока', 'корзины для наружных блоков',
        'техническая корзина', 'технические корзины',
        'ниши на фасаде', 'ниш на фасаде', 'ниша на фасаде',
        'ниши на', 'ниши для', 'ниши под',
        'ниша на', 'ниша для', 'ниша под',
        'ниш на', 'ниш для', 'ниш под',
        # Технический балкон (все падежи)
        'технический балкон', 'технического балкона', 'техническому балкону',
        'техническим балконом', 'техническом балконе',
        'технические балконы', 'технических балконов',
        'техбалкон', 'техбалкона', 'техбалкону',
        'техбалконом', 'техбалконе',
        'балкон для кондиционера', 'балконы для кондиционеров',
        'балкон под кондиционер', 'балконы под кондиционеры',
        'техническая зона', 'технические зоны',
        'техническое помещение', 'технические помещения',
        'ниша для кондиционера', 'ниши для кондиционеров',
        'ниша под кондиционер', 'ниши под кондиционеры',
        'место для наружного блока', 'места для наружных блоков',
        # Фреонопровод (все падежи)
        'фреонопровод', 'фреонопровода', 'фреонопроводов', 'фреонопроводы',
        'фреонопроводами', 'фреонопроводах',
        'фреоновая магистраль', 'фреоновые магистрали',
        'фреоновая трасса', 'фреоновые трассы',
        'прокладка фреонопровода', 'прокладка фреонопроводов',
        'прокладка фреоновой магистрали', 'прокладка фреоновых магистралей',
        'медные трубы для кондиционера', 'медные трубки для фреона',
        'фреоновая линия', 'фреоновые линии',
        'трасса для фреона', 'трассы для фреона',
        'фреон', 'фреона', 'фреоном',
        # Центральное кондиционирование
        'центральное кондиционирование', 'центрального кондиционирования',
        'центральную систему кондиционирования', 'центральной системой кондиционирования',
        'централизованное кондиционирование', 'централизованного кондиционирования',
        'централизованная система', 'централизованные системы',
        # VRF-система (все падежи)
        'VRF', 'VRF-система', 'VRF-системы', 'VRF-систему', 'VRF-системой',
        'VRF-системах', 'VRF система', 'VRF системы',
        'vrf', 'vrf-система', 'vrf-системы',
        'VRV', 'VRV-система', 'VRV-системы',
        'мультизональная система', 'мультизональные системы',
        'переменный расход хладагента', 'система с переменным расходом хладагента',
        # Chiller-fancoil (все падежи)
        'чиллер', 'чиллера', 'чиллеров', 'чиллеры',
        'чиллерами', 'чиллерах',
        'фанкойл', 'фанкойла', 'фанкойлов', 'фанкойлы',
        'фанкойлами', 'фанкойлах',
        'чиллер-фанкойл', 'чиллер фанкойл', 'chiller-fancoil',
        'chiller', 'fancoil', 'chiller-fancoil система',
        'система чиллер-фанкойл', 'центральная система с чиллером',
        # Другие системы кондиционирования
        'мультизональная VRF-система', 'мультизональная система кондиционирования',
        'индивидуальная система кондиционирования', 'индивидуального кондиционирования',
        'автономная система кондиционирования', 'автономного кондиционирования',
        'крышная система кондиционирования', 'крышные системы',
        # Наружные блоки (все падежи)
        'наружный блок', 'наружного блока', 'наружному блоку',
        'наружным блоком', 'наружном блоке',
        'наружные блоки', 'наружных блоков',
        'внешний блок', 'внешнего блока', 'внешние блоки',
        'внутренний блок', 'внутреннего блока', 'внутренние блоки',
        # Оборудование и установка
        'установка кондиционера', 'установка кондиционеров',
        'монтаж кондиционера', 'монтаж кондиционеров',
        'подключение кондиционера', 'подключение кондиционеров',
        'заправка фреоном', 'заправка фреона',
        'кондиционер готов', 'кондиционеры установлены',
        'кондиционер входит в комплектацию', 'кондиционер не входит',
        # Типы систем
        'канальная система', 'канальные системы',
        'кассетная система', 'кассетные системы',
        'колонная система', 'колонные системы',
        'настенная система', 'настенные системы',
        'потолочная система', 'потолочные системы',
        # Дополнительные термины
        'хладагент', 'хладагента', 'хладагентом',
        'дренаж', 'дренажа', 'дренажом',
        'кондиционер с инвертором', 'инверторное кондиционирование',
        'энергоэффективное кондиционирование', 'энергосберегающее кондиционирование',
        'климатическая система', 'климатические системы',
        'климат-контроль', 'климат контроля',
        '[кондиционирование', 'кондиционирование]'
    ]
    
    # Ищем предложения с ключевыми словами
    conditioning_info = extract_sentences_with_keywords(text, conditioning_keywords, max_sentences=12)
    
    # Если ничего не нашли - пробуем найти контекст вокруг ключевых слов
    if not conditioning_info:
        for keyword in conditioning_keywords:
            if keyword_in_text(keyword, text.lower()):
                idx = find_keyword_in_text(keyword, text.lower())
                start = max(0, idx - 60)
                end = min(len(text), idx + len(keyword) + 120)
                context = text[start:end].strip()
                if context and len(context) > 10:
                    conditioning_info = context
                    break
    
    info['Кондиционирование'] = conditioning_info

    # Применяем пост-обработку
    info['Кондиционирование'] = post_process_text(
        info['Кондиционирование'], 
        conditioning_keywords, 
        max_sentences=15
    )
    
    # ============ ОТОПЛЕНИЕ ============
    
    # Расширенный список ключевых слов для отопления
    heating_keywords = [
        # Отопление (все падежи)
        'отопление', 'отопления', 'отоплением', 'отоплении',
        'отопитель', 'отопительная', 'отопительное', 'отопительные', 'отопительный',
        'отопительной', 'отопительных', 'отопительным',
        # Разводка отопления (без общего слова "разводка" самого по себе -
        # оно слишком общее и ловит заодно "разводку электрики"; оставляем
        # только словосочетания, однозначно относящиеся к отоплению)
        'разводка отопления', 'разводку отопления', 'разводкой отопления',
        'разводки отопления', 'разводка труб отопления', 'разводку труб отопления',
        'горизонтальная разводка', 'горизонтальной разводки', 'горизонтальную разводку',
        'вертикальная разводка', 'вертикальной разводки', 'вертикальную разводку',
        'горизонтальное отопление', 'вертикальное отопление',
        'горизонтальная система', 'вертикальная система',
        # Радиаторы (все падежи)
        'радиатор', 'радиатора', 'радиаторов', 'радиаторы', 'радиаторами', 'радиаторах',
        'батарея', 'батареи', 'батарей', 'батареями', 'батареях',
        'конвектор', 'конвектора', 'конвекторов', 'конвекторы', 
        'внутрипольные', 'внутрипольный', 'внутрипольное', 'внутриполь',
        'панельный радиатор', 'алюминиевый радиатор', 'биметаллический радиатор',
        'стальной радиатор', 'чугунный радиатор',
        # Счетчики (все падежи)
        'счетчик', 'счетчика', 'счетчиков', 'счетчики', 'счетчиками', 'счетчиках',
        'счётчик', 'счётчика', 'счётчиков', 'счётчики', 'счётчиками', 'счётчиках',
        'индивидуальный счетчик', 'индивидуального счетчика', 'индивидуальные счетчики',
        'индивидуальный счётчик', 'индивидуального счётчика', 'индивидуальные счётчики',
        'индивидуальных счетчиков', 'индивидуальным счетчиком',
        'индивидуальных счётчиков', 'индивидуальным счётчиком',
        'прибор учета', 'приборы учета', 'приборов учета', 'приборами учета',
        'прибор учёта', 'приборы учёта', 'приборов учёта', 'приборами учёта',
        'теплосчетчик', 'теплосчетчика', 'теплосчетчиков', 'теплосчетчики',
        'теплосчётчик', 'теплосчётчика', 'теплосчётчиков', 'теплосчётчики',
        # Котельная (все падежи)
        'котельная', 'котельной', 'котельную', 'котельные', 'котельных',
        'собственная котельная', 'автономная котельная', 'газовая котельная',
        'электрическая котельная', 'крышная котельная', 'индивидуальная котельная',
        'центральная котельная', 'встроенная котельная',
        # Индивидуальный теплный пункт
        'итп', 'индивидуальный тепловой пункт',
        # Теплоноситель
        'теплоноситель', 'теплоносителя', 'теплоносителем',
        'теплоснабжение', 'теплоснабжения',
        # Трубы и система
        'трубы отопления', 'трубопровод отопления',
        'система отопления', 'системы отопления', 'системе отопления',
        'двухтрубная система', 'однотрубная система',
        'поквартирное отопление', 'индивидуальное отопление', 'автономное отопление',
        'центральное отопление', 'централизованное отопление',
        # Теплый пол
        'теплый пол', 'теплых полов', 'теплыми полами', 'теплые полы',
        'тёплый пол', 'тёплых полов', 'тёплыми полами', 'тёплые полы',
        'водяной теплый пол', 'электрический теплый пол',
        'водяного теплого пола', 'электрического теплого пола',
        'водяной тёплый пол', 'электрический тёплый пол',
        'инфракрасный пол', 'подогрев пола',
        # Регулировка
        'терморегулятор',  'терморегуляторы', 
        'термостат', 'термоголовка', 'терморегули',
        'регулировка отопления', 'терморегулировка отопления',
        # Дополнительные термины
        'отопительный прибор', 'отопительные приборы',
        'тепловой пункт', 'теплопункт', 'ИТП', 'индивидуальный тепловой пункт',
        'коллектор', 'коллекторная группа',
        # Камины (все падежи)
        'камин', 'камина', 'камину', 'камином', 'камине',
        'камины', 'каминов', 'каминам', 'каминами', 'каминах',
        'каминный', 'каминная', 'каминное', 'каминные', 'каминного',
        'каминной', 'каминных', 'каминным', 'каминную',
        'электрокамин', 'электрокамина', 'электрокаминов', 'электрокамины',
        'биокамин', 'биокамина', 'биокаминов', 'биокамины',
        # Типы каминов
        'настоящий камин', 'настоящего камина', 'настоящие камины',
        'газовый камин', 'газового камина', 'газовые камины',
        'дровяной камин', 'дровяного камина', 'дровяные камины',
        'закрытый камин', 'закрытого камина', 'закрытые камины',
        'островной камин', 'островного камина', 'островные камины',
        'пристенный камин', 'пристенного камина', 'пристенные камины',
        'встроенный камин', 'встроенного камина', 'встроенные камины',
        'подвесной камин', 'подвесного камина', 'подвесные камины',
        'угловой камин', 'углового камина', 'угловые камины',
        # Каминная зона / Каминный зал
        'пространство для камина', 'пространства для камина',
        # Шахта для камина
        'шахта камина', 'шахты камина', 'шахту камина', 'шахтой камина',
        'каминная шахта', 'каминной шахты', 'каминную шахту',
        'труба для камина', 'трубы для камина', 'труб для камина',
        'дымовой канал', 'дымового канала', 'дымовые каналы',
        'дымовых каналов', 'дымовыми каналами'
    ]
    
    # Ищем предложения с ключевыми словами
    heating_info = extract_sentences_with_keywords(text, heating_keywords, max_sentences=12)
    
    # Если ничего не нашли - пробуем найти контекст вокруг ключевых слов
    if not heating_info:
        for keyword in heating_keywords:
            if keyword_in_text(keyword, text.lower()):
                idx = find_keyword_in_text(keyword, text.lower())
                start = max(0, idx - 60)
                end = min(len(text), idx + len(keyword) + 120)
                context = text[start:end].strip()
                if context and len(context) > 10:
                    heating_info = context
                    break
    
    info['Отопление'] = heating_info

    # Применяем пост-обработку
    info['Отопление'] = post_process_text(
        info['Отопление'], 
        heating_keywords, 
        max_sentences=15
    )
    
    # ============ ВОДОСНАБЖЕНИЕ ============
    
    # Расширенный список ключевых слов для водоснабжения
    water_keywords = [
        # Водоснабжение (все падежи)
        'водоснабжение', 'водоснабжения', 'водоснабжением', 'водоснабжении',
        'водоснабжен', 'водоснабжа',
        # Очистка воды (все падежи)
        'очистка воды', 'очистку воды', 'очистке воды', 'очисткой воды',
        'очистка', 'очистку', 'очистке', 'очисткой', 'очистки',
        'водоочистка', 'водоочистки', 'водоочисткой',
        'трехступенчатая', 'трёхступенчатая', '3-х ступенчатая',
        'трехступенчатой', 'трёхступенчатой', '3-х ступенчатой',
        'четырехступенчатая', 'четырёхступенчатая', '4-х ступенчатая',
        'четырехступенчатой', 'четырёхступенчатой', '4-х ступенчатой',
        'пятиступенчатая', 'пятиступенчатой', '5-ти ступенчатая', '5-ти ступенчатой',
        # Фильтрация (все падежи)
        'фильтрация', 'фильтрации', 'фильтрацию', 'фильтрацией',
        'фильтрова', 'фильтрую', 'фильтруе',
        # Фильтры (все падежи)
        'фильтр', 'фильтра', 'фильтров', 'фильтры', 'фильтрами', 'фильтрах',
        'фильтровую', 'фильтровая', 'фильтровое', 'фильтровый', 'фильтровые',
        # Чистая вода
        'чистая вода', 'чистую воду', 'чистой воды', 'чистую воду',
        'чистой воде', 'чистое водоснабжение', 'чистота воды',
        # Подогрев воды
        'подогрев воды', 'подогревом воды', 'подогрева воды',
        'горячее водоснабжение', 'горячей воды', 'горячая вода',
        'холодное водоснабжение', 'холодной воды', 'холодная вода',
        'бойлер', 'бойлерная', 'бойлеры',
        'подогрев воды', 'догрев воды',
        'подогрева воды', 'догрева воды',
        # Водоподготовка
        'водоподготовка', 'водоподготовки', 'водоподготовку',
        'водоочистка', 'водоочистки',
        # Системы водоснабжения
        'система водоснабжения', 'системы водоснабжения',
        'центральное водоснабжение', 'автономное водоснабжение',
        'система хвс', 'системы хвс', 'системой хвс', 'систем хвс',
        # Связанные термины
        'водомер', 'водосчетчик', 'учет воды', 'водяной',
        'питьевая вода', 'питьевое водоснабжение', 'питьевой воды',
        'техническая вода', 'техническое водоснабжение',
    ]
    
    # Ищем предложения с ключевыми словами
    water_info = extract_sentences_with_keywords(text, water_keywords, max_sentences=12)
    
    # Если ничего не нашли - пробуем найти контекст вокруг ключевых слов
    if not water_info:
        for keyword in water_keywords:
            if keyword_in_text(keyword, text.lower()):
                idx = find_keyword_in_text(keyword, text.lower())
                start = max(0, idx - 60)
                end = min(len(text), idx + len(keyword) + 120)
                context = text[start:end].strip()
                if context and len(context) > 10:
                    water_info = context
                    break
    
    info['Водоснабжение'] = water_info

    # Применяем пост-обработку
    info['Водоснабжение'] = post_process_text(
        info['Водоснабжение'], 
        water_keywords, 
        max_sentences=15
    )
    
    # ============ ЭЛЕКТРОСНАБЖЕНИЕ ============
    
    # Расширенный список ключевых слов для электроснабжения
    electricity_keywords = [
        # Электроснабжение (все падежи)
        'электроснабжение', 'электроснабжения', 'электроснабжением', 'электроснабжении',
        'электроснабжа', 'электрообеспечение', 'электрообеспечения',
        '[электроснабжение', 'электроснабжение]',
        # Электричество
        'электричество', 'электричества', 'электричеством',
        'электроэнергия', 'электроэнергии', 'электроэнергией',
        # Напряжение
        'напряжение', 'напряжения', 'напряжением',
        '220', '220В', '220 вольт',
        '380', '380В', '380 вольт',
        'вольт', 'вольтах',
        # Мощность (все падежи)
        'мощность', 'мощности', 'мощностью', 'мощностей',
        'кВт', 'квт', 'кВт/ч', 'квт/ч', 'киловатт', 'киловатта',
        'киловатт', 'мегаватт', 'ватт',
        'электрическая мощность', 'выделенная мощность',
        'заявленная мощность', 'разрешенная мощность',
        'подведенная мощность', 'установленная мощность',
        'мощность электрической нагрузки',
        'от 10 до 12 кВт', 'от 10 до 15 кВт',
        '10-12 кВт', '10-14 кВт', '10-15 кВт', 
        '10 кВт', '11 кВт', '12 кВт', '13 кВт', '14 кВт', '15 кВт',
        # Разводка (все падежи)
        'разводка', 'разводку', 'разводкой', 'разводке', 'разводки',
        'электропроводка', 'электропроводки', 'электропроводкой',
        'электроразводка', 'электроразводки', 'электроразводкой',
        'проводка', 'проводки', 'проводкой',
        'электрическая разводка', 'скрытая проводка', 'открытая проводка',
        'внутриквартирная разводка', 'разводка выполнена из меди',
        # Розетки (все падежи)
        'розетка', 'розетки', 'розеток', 'розеткам', 'розетками', 'розетках',
        'электрическая розетка', 'электрические розетки',
        'количество розеток', 'подключение розеток',
        'двойная розетка', 'тройная розетка', 'блок розеток',
        'розетки и освещение', 'розетки продуманы',
        # Щитки (все падежи)
        'щиток', 'щитка', 'щитков', 'щитки', 'щитками', 'щитках',
        'электрощит', 'электрощита', 'электрощитов', 'электрощиты',
        'распределительный щит', 'распределительного щита',
        'квартирный щит', 'этажный щит', 'вводной щит',
        'автоматический выключатель', 'автомат', 'УЗО',
        'дифавтомат', 'дифференциальный автомат',
        'щиток с автоматами', 'защитить технику от перепадов напряжения',
        # Кабели и провода
        'кабель', 'кабеля', 'кабелей', 'кабели', 'кабелями',
        'провода', 'проводов', 'проводами',
        'электрический кабель', 'силовой кабель',
        'медный провод', 'алюминиевый провод',
        'разводка выполнена из меди', 'медь',
        # Электрооборудование
        'электрооборудование', 'электрооборудования',
        'электрические приборы', 'электроприборы',
        # Заземление
        'заземление', 'заземления', 'заземлением',
        'защитное заземление', 'контур заземления',
        # Дополнительные термины
        'электроустановка', 'электроустановки',
        'электросчетчик', 'электросчетчика', 'электросчетчиков',
        'электрический счетчик', 'учет электроэнергии',
        'электрический подогрев', 'электроотопление',
        'электрический пол', 'электрические теплые полы',
        'резервное питание', 'бесперебойное питание',
        'генератор', 'генератора', 'генераторов',
        'электрическая сеть', 'электросеть',
        'ввод электричества', 'подключение электричества',
        'электрическая плита', 'электроплита',
        'электроснабжение квартир', 'электроснабжение дома',
        'электрическая мощность квартиры', 'мощность квартиры',
        # Дополнительные фразы с сайта
        'мощность электрической нагрузки',
        'внутриквартирная разводка', 'меди',
        'защитить технику от перепадов напряжения'
    ]
    
    # Ищем предложения с ключевыми словами
    electricity_info = extract_sentences_with_keywords(text, electricity_keywords, max_sentences=12)
    
    # Если ничего не нашли - пробуем найти контекст вокруг ключевых слов
    if not electricity_info:
        for keyword in electricity_keywords:
            if keyword_in_text(keyword, text.lower()):
                idx = find_keyword_in_text(keyword, text.lower())
                start = max(0, idx - 60)
                end = min(len(text), idx + len(keyword) + 120)
                context = text[start:end].strip()
                if context and len(context) > 10:
                    electricity_info = context
                    break
    
    info['Электроснабжение'] = electricity_info

    # Применяем пост-обработку
    info['Электроснабжение'] = post_process_text(
        info['Электроснабжение'], 
        electricity_keywords, 
        max_sentences=15
    )

    # ============ ЛИФТЫ ============
    
    # Расширенный список ключевых слов для лифтов (все возможные формы)
    lifts_keywords = [
        # Основные термины (все падежи)
        'лифт', 'лифта', 'лифту', 'лифтом', 'лифте',
        'лифты', 'лифтов', 'лифтам', 'лифтами', 'лифтах',
        'лифтовой', 'лифтовая', 'лифтовое', 'лифтовые', 'лифтового',
        'лифтовой', 'лифтовых', 'лифтовым', 'лифтовую',
        # Типы лифтов
        'пассажирский лифт', 'пассажирского лифта', 'пассажирские лифты',
        'пассажирских лифтов', 'пассажирским лифтом',
        'грузовой лифт', 'грузового лифта', 'грузовые лифты',
        'грузовых лифтов', 'грузовым лифтом',
        'грузопассажирский лифт', 'грузопассажирского лифта', 
        'грузопассажирские лифты', 'грузопассажирских лифтов',
        'сервисный лифт', 'сервисного лифта', 'сервисные лифты',
        'сервисных лифтов', 'сервисным лифтом',
        'служебный лифт', 'служебного лифта', 'служебные лифты',
        'служебных лифтов', 'служебным лифтом',
        'пожарный лифт', 'пожарного лифта', 'пожарные лифты',
        'пожарных лифтов', 'пожарным лифтом',
        'больничный лифт', 'больничного лифта', 'больничные лифты',
        # Характеристики лифтов
        'высокоскоростной лифт', 'высокоскоростного лифта', 'высокоскоростные лифты',
        'высокоскоростных лифтов', 'высокоскоростным лифтом',
        'скоростной лифт', 'скоростного лифта', 'скоростные лифты',
        'скоростных лифтов', 'скоростным лифтом',
        'бесшумный лифт', 'бесшумного лифта', 'бесшумные лифты',
        'бесшумных лифтов', 'бесшумным лифтом',
        'тихий лифт', 'тихого лифта', 'тихие лифты',
        'тихих лифтов', 'тихим лифтом',
        'увеличенная кабина', 'увеличенной кабины', 'увеличенные кабины',
        'увеличенных кабин', 'увеличенной кабиной',
        'просторная кабина', 'просторной кабины', 'просторные кабины',
        'просторных кабин', 'просторной кабиной',
        'вместительный лифт', 'вместительного лифта', 'вместительные лифты',
        'вместительных лифтов', 'вместительным лифтом',
        # Лифты с панорамным остеклением
        'лифт с панорамным остеклением', 'лифта с панорамным остеклением',
        'лифты с панорамным остеклением', 'лифтов с панорамным остеклением',
        'панорамный лифт', 'панорамного лифта', 'панорамные лифты',
        'панорамных лифтов', 'панорамным лифтом',
        'лифт с панорамной стеной', 'лифта с панорамной стеной',
        'лифты с панорамной стеной', 'лифтов с панорамной стеной',
        'стеклянный лифт', 'стеклянного лифта', 'стеклянные лифты',
        'стеклянных лифтов', 'стеклянным лифтом',
        'прозрачный лифт', 'прозрачного лифта', 'прозрачные лифты',
        'прозрачных лифтов', 'прозрачным лифтом',
        'лифт со стеклянной стеной', 'лифта со стеклянной стеной',
        'лифты со стеклянной стеной', 'лифтов со стеклянной стеной',
        'обзорный лифт', 'обзорного лифта', 'обзорные лифты',
        'обзорных лифтов', 'обзорным лифтом',
        'лифт-панорама', 'лифта-панорама', 'лифты-панорама',
        # Лифт в паркинг
        'лифт в паркинг', 'лифта в паркинг', 'лифты в паркинг',
        'лифт со спуском в паркинг', 'лифта со спуском в паркинг',
        'лифты со спуском в паркинг', 'лифтов со спуском в паркинг',
        'лифт идет в паркинг', 'лифта идет в паркинг',
        'лифт в подземный паркинг', 'лифта в подземный паркинг',
        'лифты в подземный паркинг', 'лифтов в подземный паркинг',
        'спуск в паркинг на лифте', 'спуска в паркинг на лифте',
        'подъем из паркинга на лифте', 'подъема из паркинга на лифте',
        'лифт на парковку', 'лифта на парковку', 'лифты на парковку',
        'лифт до паркинга', 'лифта до паркинга', 'лифты до паркинга',
        'транспортный лифт', 'транспортного лифта', 'транспортные лифты',
        'транспортных лифтов', 'транспортным лифтом',
        # Умные лифты
        'умный лифт', 'умного лифта', 'умные лифты',
        'умных лифтов', 'умным лифтом',
        'интеллектуальный лифт', 'интеллектуального лифта', 'интеллектуальные лифты',
        'интеллектуальных лифтов', 'интеллектуальным лифтом',
        'распознавание по лицу', 'распознавание лиц', 'биометрическое распознавание',
        'распознавание лиц в лифте', 'биометрия в лифте',
        'отвозит на нужный этаж', 'отвозит на этаж', 'доставка на этаж',
        'автоматическая доставка на этаж', 'бесконтактный лифт',
        'бесконтактного лифта', 'бесконтактные лифты',
        'вызов лифта по расписанию', 'вызов лифта по времени',
        'диспетчерский лифт', 'диспетчерского лифта',
        'лифт с голосовым управлением', 'лифта с голосовым управлением',
        'лифты с голосовым управлением', 'голосовое управление лифтом',
        'сенсорный лифт', 'сенсорного лифта', 'сенсорные лифты',
        'тач-панель в лифте', 'сенсорная панель лифта',
        # Марки лифтов
        'OTIS', 'Отис', 'Коне', 'KONE', 'Schindler', 'Шиндлер',
        'BLT', 'БЛТ', 'OYO', 'ОЙО', 'Mitsubishi', 'Мицубиси',
        'ThyssenKrupp', 'ТиссенКрупп', 'Тиссен-Крупп',
        'LG', 'ЭлДжи', 'Toshiba', 'Тошиба', 'Hitachi', 'Хитачи',
        'Fujitec', 'Фудзитек', 'Hyundai', 'Хендай', 'Samsung', 'Самсунг',
        'Express', 'Экспресс', 'Mitsubishi Electric', 'Мицубиси Электрик',
        'Orona', 'Орона', 'Kone', 'Kleemann', 'Клеманн',
        'Euro Lifts', 'Евро Лифтс', 'City Lift', 'Сити Лифт',
        'Severny Lift', 'Северный Лифт', 'Мослифт', 'Мослифт',
        'Калужский лифтовый завод', 'КЛЗ', 'Щербинский лифтовый завод',
        'Лифтмаш', 'Карачаровский механический завод',
        'CEO ELEVATOR', 'CEO Elevator', 'CEO лифты',
        'МЭЛ', 'МЭЛ лифты', 'MEL', 'КМЗ', 'Карачарово',
        # Музыка в лифте
        'музыка в лифте', 'музыка в лифтах', 'звук в лифте','аудиосистема в лифте',
        # Грузоподъемность
        'грузоподъемность', 'грузоподъемностью', 'грузоподъемности',
        'грузоподъемность лифта', 'нагрузка лифта',
        'пассажировместимость', 'пассажировместимостью', 'пассажировместимости',
        'вместимость лифта', 'вместимостью лифта',
        # Количество лифтов
        'количество лифтов', 'число лифтов', 'кол-во лифтов',
        'лифтов на этаж', 'лифтов в подъезде',
        'лифтов в секции', 'лифтов в корпусе',
        # Дополнительные фразы
        'лифтовая кабина', 'лифтовой холл', 'лифтовая шахта',
        'кабина лифта', 'кабины лифта', 'кабиной лифта',
        'остановки лифта', 'этажность лифта',
        'режим работы лифта', 'режим работы лифтов',
        'технический лифт', 'технического лифта', 'технические лифты',
        'грузовой лифт для мебели', 'грузовой лифт для стройматериалов',
        'лифт для инвалидов', 'лифт для маломобильных групп',
        'инклюзивный лифт', 'доступный лифт',
    ]
    
    # Ищем предложения с ключевыми словами
    lifts_info = extract_sentences_with_keywords(text, lifts_keywords, max_sentences=12)
    
    info['Лифты, марка'] = lifts_info

    # Применяем пост-обработку
    info['Лифты, марка'] = post_process_text(
        info['Лифты, марка'], 
        lifts_keywords, 
        max_sentences=15
    )
    
    # ============ ДОП. ИНФО И ФИШКИ ============
    
    # Расширенный список ключевых слов для доп. инфо и фишек
    features_keywords = [
        # ===== УМНЫЙ ДОМ =====
        'умный дом', 'умного дома', 'умному дому', 'умным домом', 'умном доме',
        'умная квартира', 'умной квартиры', 'умную квартиру', 'умной квартирой',
        'умное здание', 'умного здания', 'умному зданию', 'умным зданием',
        'система умный дом', 'система умная квартира', 'система умное здание',
        'элементы умного дома', 'опции умного дома', 'функции умного дома',
        'бесключевой доступ', 'бесключевая система доступа', 'бесконтактный доступ',
        'бесконтактный вход', 'бесконтактные домофоны', 'вход по ключ-карте',
        'доступ по индивидуальному ключу', 'доступ по ключу',
        'контроль доступа', 'система контроля доступа', 'СКУД',
        'многоуровневая система контроля доступа', 'контролируемый доступ',
        'распознавание по лицу', 'распознавание лиц', 'Face ID', 'FACE ID',
        'распознавание номеров', 'распознавание номеров машин', 'считывание номеров',
        'биометрическое распознавание', 'биометрия',
        # ===== ВИДЕОНАБЛЮДЕНИЕ =====
        'видеонаблюдение', 'видеонаблюдения', 'видеонаблюдением', 'видеонаблюдении',
        'IP-видеонаблюдение', 'IP видеонаблюдение', 'IP-камеры', 'IP камеры',
        'видеокамеры', 'видеокамера', 'видеокамер',
        'круглосуточное видеонаблюдение', 'наружное видеонаблюдение',
        'общедомовое видеонаблюдение', 'общедомовое IP-видеонаблюдение',
        'видеонаблюдение на территории', 'видеонаблюдение в паркинге',
        'видеонаблюдение в холле', 'видеонаблюдение на каждом этаже',
        'видеонаблюдение МОП', 'видеонаблюдение с сохранением записей',
        'архив видеонаблюдения', 'архив видеозаписей',
        'сохранение записей в течение месяца', 'хранение записей',
        # ===== ДОМОФОНИЯ =====
        'домофон', 'домофона', 'домофоны', 'домофонов',
        'домофонная система', 'домофонные системы',
        'видеодомофон', 'видеодомофона', 'видеодомофоны', 'видеодомофонов',
        'IP-домофон', 'IP домофон', 'IP-домофония', 'IP домофония',
        'цифровой домофон', 'цифровая домофония', 'IP-домофонами'
        'Face ID', 'с распознаванием лиц',
        'видеодомофон с Face ID', 'видеодомофон с распознаванием лиц',
        'видеодомофон в каждой квартире',
        'бесконтактные домофоны с автоматическим открыванием',
        'умные замки с IP-домофонами', 'умные замки на квартирных дверях',
        'открытие двери с помощью отпечатка пальца', 'открытие двери по коду',
        'умный замок с камерой', 'умные замки',
        # ===== МОБИЛЬНОЕ ПРИЛОЖЕНИЕ =====
        'мобильное приложение', 'мобильного приложения', 'мобильном приложении',
        'собственное приложение', 'собственное мобильное приложение',
        'приложение для резидентов', 'приложение жителя',
        'мобильный контроль доступа', 'доступ через приложение',
        'управление со смартфона', 'управление через смартфон',
        'управление через приложение', 'открытие двери через приложение',
        'вызов лифта через приложение', 'бронирование через приложение',
        'цифровые документы в приложении', 'интеллектуальный консьерж в приложении',
        'заказ сервисных услуг через приложение', 'вызов мастеров через приложение',
        # ===== СЧЕТЧИКИ И УЧЕТ =====
        'автоматическая передача показаний', 'индивидуальные приборы учета',
        'автоматический учет показаний', 'индивидуальный учет показаний',
        'автоматический учёт показаний', 'индивидуальный учёт показаний',
        'автоматический сбор показаний', 'автоматизированный сбор счетчиков',
        'поквартирный учёт', 'поквартирный учет', 'индивидуальные приборы учёта',
        'счетчики', 'счетчиков', 'интеллектуальные счетчики',
        'счётчики', 'счётчиков', 'интеллектуальные счётчики',
        'умные счетчики', 'многотарифные счетчики', 'АСКУЭ',
        'умные счётчики', 'многотарифные счётчики',
        'коллекторное помещение на этаже', 'коллекторные счетчики',
        'передача показаний счётчиков', 'коллекторные счётчики',
        'передача показаний счетчиков', 'телеметрия',
        'телеметрия и отображение в мобильном приложении',
        'регуляторы для батарей с функцией передачи показаний',
        # ===== БЕЗОПАСНОСТЬ =====
        'защита от протечек', 'система защиты от протечек',
        'датчики протечки', 'датчик протечки', 'аварийное отключение',
        'электронная задвижка', 'контроль протечки',
        'датчики дыма', 'дымоудаление', 'пожаротушение',
        'система пожаротушения', 'противопожарная система',
        'датчики движения', 'датчики разбития стекла',
        'датчик открытия окна', 'датчик открытия дверей',
        'тревожная кнопка', 'сигнализация',
        'защита от затопления', 'предотвращение затоплений',
        'система вызова персонала', 'служба мониторинга',
        # ===== КЛИМАТ И КОМФОРТ =====
        'автоматическое регулирование климата', 'климат-контроль',
        'регулирование климата', 'система климат-контроля',
        'фильтрация воздуха', 'очистка воздуха', 'вентиляция с датчиками СО',
        'датчики влажности', 'датчики температуры',
        'регуляторы температуры', 'терморегуляторы',
        'управление шторами', 'автоматические шторы',
        'управление линиями электропитания', 'умные розетки',
        'беспроводная умная розетка', 'радиоуправляемая умная розетка',
        'управление бытовыми приборами', 'радиоконтроллер',
        'дополнительные коллекторы для теплого пола',
        'индивидуальные проекты отопления',
        # ===== СВЯЗЬ И ИНТЕРНЕТ =====
        'Wi-Fi', 'WiFi', 'вай-фай', 'бесплатный Wi-Fi',
        'Wi-Fi на территории', 'Wi-Fi в лобби', 'Wi-Fi во дворе',
        'Wi-Fi в клубе резидентов', 'Wi-Fi на общественных террасах',
        'высокоскоростной Wi-Fi', 'WI-FI на территории комплекса',
        'усилитель сотового сигнала', 'усиление сигнала мобильной связи',
        'усиление сигнала в лифте', 'усиление сигнала в паркинге',
        'усилитель сигнала сотовой связи', 'индивидуальный вывод интернета',
        'индивидуальный вывод ТВ', 'IPTV', 'цифровое телевидение',
        'интернет в квартире', 'ТВ в квартире',
        'беспроводная связь', 'сотовая связь',
        # ===== СЕРВИС И УПРАВЛЕНИЕ =====
        'собственная сервисная компания', 'сервисная компания',
        'клининг общественных зон',
        'профессиональные садовники', 'садовники во дворе',
        'служба мониторинга', 'круглосуточная служба',
        'бронирование общественных залов', 'бронирование коворкинга',
        'бронирование переговорных', 'заказ сервисных услуг',
        'вызов мастеров', 'ремонтные службы',
        # ===== ДОПОЛНИТЕЛЬНЫЕ ФИШКИ =====
        'лифты без помощи рук', 'вызов лифта без касания',
        'сервисный вход для курьеров', 'отдельный вход для курьеров',
        'сервисный вход для почтальонов', 'отдельный сервисный вход',
        'закрытая территория', 'огороженная территория',
        'двор без машин', 'безмашинный двор',
        'контроль гостевого доступа', 'гостевой доступ',
        'удалённое подключение к паркингу', 'удаленный доступ к паркингу',
        'собственное приложение с видеодомофоном',
        'индивидуальные проекты', 'индивидуальные решения',
        # ===== ОБОРУДОВАНИЕ И СИСТЕМЫ =====
        'iRidi', 'IRidi', 'оборудование iRidi', 'система iRidi',
        'слаботочный щит', 'слаботочный щиток',
        'слаботочный щит в каждой квартире',
        'система управления доступом', 'контроль сервис',
        'усилитель сотового сигнала в шахте лифта',
        'усилитель сотового сигнала в паркинге',
        'телеметрия', 'телеметрическая система',
        'многотарифные АСКУЭ', 'АСКУЭ',
        'автоматическое открывание дверей',
        # ===== СИСТЕМЫ КОНТРОЛЯ =====
        'система считывания номеров', 'система распознавания номеров',
        'контроль номеров машин', 'считывание номеров машин',
        'распознавание лиц в лифте', 'распознавание лиц в паркинге',
        'контроль гостевого доступа', 'гостевой доступ в паркинг',
        'система контроля въезда', 'контроль въезда',
        # ===== ПРИБОРЫ И УСТРОЙСТВА =====
        'индивидуальные приборы учета', 'поквартирные приборы учета',
        'приборы учета воды', 'приборы учета тепла',
        'приборы учета электроэнергии', 'счетчики воды',
        'счетчики тепла', 'счетчики электроэнергии',
        'автоматическая передача показаний счетчиков',
        'автоматический сбор показаний счетчиков',
        'дистанционный сбор показаний',
        'умные счетчики воды', 'умные счетчики тепла',
        # ===== РАЗНОЕ =====
        'инновационные решения', 'современные технологии',
        'цифровые технологии', 'интеллектуальные системы',
        'автоматизированные системы', 'автоматизация',
    ]
    
    # Ищем предложения с ключевыми словами для фишек
    features_info = extract_sentences_with_keywords(text, features_keywords, max_sentences=20)
    
    # Если ничего не нашли - пробуем найти контекст вокруг ключевых слов
    if not features_info:
        for keyword in features_keywords:
            if keyword_in_text(keyword, text.lower()):
                idx = find_keyword_in_text(keyword, text.lower())
                start = max(0, idx - 80)
                end = min(len(text), idx + len(keyword) + 200)
                context = text[start:end].strip()
                if context and len(context) > 20:
                    features_info = context
                    break
    
    # Сохраняем информацию о фишках
    info['Фишки (доп. инф-ция)'] = features_info

    # Применяем пост-обработку
    info['Фишки (доп. инф-ция)'] = post_process_text(
        info['Фишки (доп. инф-ция)'], 
        features_keywords, 
        max_sentences=15
    )
        
    # ============ ПАРКОВКА ============
    
    # Список ключевых слов для поиска парковки (все возможные формы)
    parking_keywords = [
        # Парковка (все падежи)
        'парковка', 'парковки', 'парковку', 'парковкой', 'парковке',
        'парковок', 'парковкам', 'парковками', 'парковках',
        # Паркинг (все падежи)
        'паркинг', 'паркинга', 'паркингом', 'паркинге', 'паркингу',
        'паркингов', 'паркингам', 'паркингами', 'паркингах',
        # Автостоянка (все падежи)
        'автостоянка', 'автостоянк', 'автостоянки', 'автостоянкой',
        'автостоянке', 'автостоянками', 'автостоянках', 'автостоянку',
        # Машиноместа (все падежи)
        'машиноместо', 'машиноместа', 'машиномест', 'машиноместу', 'машиноместом',
        'машиноместами', 'машиноместах',
        'машино-место', 'машино-места', 'машино-мест', 'машино-месту', 'машино-местом',
        'машино-местами', 'машино-местах',
        # Парковочные (все падежи)
        'парковочных', 'парковочные', 'парковочным', 'парковочного', 'парковочной',
        'парковочное', 'парковочный',
        # Типы парковок
        'подземный', 'подземного', 'подземном', 'подземным', 'подземная', 'подземной', 'подземную',
        'наземный', 'наземная', 'наземной', 'наземном', 'наземную',
        'многоуровневый', 'многоуровневая', 'многоуровневое', 'многоуровневом',
        'стилобат', 'стилобате', 'стилобатная',
        'механизированный', 'автоматический пар', 'роботизированный',
        'гостевая пар', 'гостевой пар', 'гостевую пар', 'гостевом пар', 'гостевые пар', 'гостевых пар',
        'гостевые маш', 'гостевых маш', 'открытых маш', 'закрытых маш',
        'открытая пар', 'открытой пар', 'открытую пар', 'открытом пар',
        'закрытая пар', 'закрытой пар', 'закрытую пар', 'закрытом пар',
        # Сокращения
        'м/м',
        # Составные
        'парковочное место', 'парковочные места', 'парковочных мест',
        'гостевая парковка', 'гостевой паркинг',
        'подземный паркинг', 'подземная парковка',
        'наземная парковка', 'наземный паркинг',
    ]
    
    # Ищем предложения с ключевыми словами
    info['Парковка'] = extract_sentences_with_keywords(text, parking_keywords, max_sentences=5)
    
    # Если ничего не нашли - пробуем найти контекст вокруг ключевых слов
    if not info['Парковка']:
        for keyword in parking_keywords:
            if keyword_in_text(keyword, text.lower()):
                idx = find_keyword_in_text(keyword, text.lower())
                start = max(0, idx - 60)
                end = min(len(text), idx + len(keyword) + 120)
                context = text[start:end].strip()
                if context and len(context) > 10:
                    info['Парковка'] = context
                    break

    # Применяем пост-обработку
    info['Парковка'] = post_process_text(
        info['Парковка'], 
        parking_keywords, 
        max_sentences=15
    )
    
    # ============ ТИПЫ ПАРКОВОК ============
    
    parking_types_keywords = {
        'Подземный': ['подземный', 'подземная', 'подземное', 'подземного', 'подземном', 'подземным'],
        'Наземный организованный': ['наземный', 'наземная', 'наземной', 'наземном', 'открытая', 'открытой'],
        'Наземный многоуровневый': ['многоуровневый', 'многоуровневая', 'многоуровневом'],
        'Паркинг в стилобате': ['стилобат', 'стилобате'],
        'Механизированный': ['механизированный', 'автоматический', 'роботизированный'],
        'Гостевой': ['гостевая', 'гостевой', 'гостевую', 'гостевом', 'гостевые'],
        'Стихийный': ['стихийная', 'стихийный'],
    }
    
    found_types = []
    for ptype, keywords in parking_types_keywords.items():
        for keyword in keywords:
            if keyword_in_text(keyword, text.lower()):
                found_types.append(ptype)
                break
    
    info['Паркинг'] = '; '.join(found_types) if found_types else ""
    
    # ============ Увеличенные машиноместа ============
    
    info['Увеличенные машиноместа'] = ""
    keywords = ['увеличенные', 'увеличенных', 'увеличенным', 'увеличенного', 'широкие']
    sentences = re.split(r'[.!?]+', text)
    for sentence in sentences:
        sentence = sentence.strip()
        if not sentence:
            continue
        if ('машиномест' in sentence.lower() or 'машиноместа' in sentence.lower()) and \
           any(k.lower() in sentence.lower() for k in keywords):
            info['Увеличенные машиноместа'] = ' '.join(sentence.split())
            break
    
    # ============ Зарядки для электромобилей ============
    
    info['Наличие зарядки для электрокара'] = ""
    keywords = [
        'зарядк', 'зарядных', 'зарядное', 'зарядной', 'зарядная', 'зарядные',
        'электрозарядк',  'электрозарядн',  'электрозарядок',  'электрозаряд', 
        'электрокар',  'электрокаров'
    ]
    sentences = re.split(r'[.!?]+', text)
    found = []
    for sentence in sentences:
        sentence = sentence.strip()
        if not sentence:
            continue
        for keyword in keywords:
            if keyword.lower() in sentence.lower():
                if 'электромобил' in sentence.lower() or 'электрокар' in sentence.lower():
                    found.append(' '.join(sentence.split()))
                    break
    
    if found:
        info['Наличие зарядки для электрокара'] = '. '.join(found[:3]) + '.'
    
    # ============ МОТО-МЕСТА ============
    
    # Расширенный список ключевых слов для мото-мест (все возможные формы)
    moto_keywords = [
        # Основные термины (все падежи)
        'мото-место', 'мото-места', 'мото-мест', 'мото-месту', 'мото-местом', 'мото-месте',
        'мото-местами', 'мото-местах', 'мото-местам',
        'мотоместо', 'мотоместа', 'мотомест', 'мотоместу', 'мотоместом', 'мотоместе',
        'мотоместами', 'мотоместах', 'мотоместам',
        'мото-парковка', 'мото-парковки', 'мото-парковку', 'мото-парковкой', 'мото-парковке',
        'мотопарковка', 'мотопарковки', 'мотопарковку', 'мотопарковкой', 'мотопарковке',
        # Мотоциклы (все падежи)
        'мотоцикл', 'мотоцикла', 'мотоциклов', 'мотоциклы', 'мотоциклами', 'мотоциклах',
        'мотоциклет', 'мотоциклетный',
        # Связанные термины
        'место для мотоцикла', 'места для мотоциклов',
        'парковка для мотоциклов', 'парковка для мото',
        'стоянка для мотоциклов', 'стоянка для мото',
        'мотостоянка', 'мото-стоянка',
        'паркинг для мотоциклов', 'паркинг для мото',
        'гараж для мотоцикла', 'гаражи для мотоциклов',
        # Количество
        'количество мото-мест', 'количество мотомест',
        'число мото-мест', 'число мотомест',
        'кол-во мото-мест', 'кол-во мотомест',
        'предусмотрено мото-мест', 'предусмотрено мотомест',
        # Расположение
        'мото-места в паркинге', 'мото-места на парковке',
        'мотоместа в паркинге', 'мотоместа на парковке',
        'мото-места на подземном паркинге', 'мотоместа на подземном паркинге',
        'мото-места на наземном паркинге', 'мотоместа на наземном паркинге',
        'мото-места в стилобате', 'мотоместа в стилобате',
        # Размеры и характеристики
        'увеличенные мото-места', 'увеличенные мотоместа',
        'широкие мото-места', 'широкие мотоместа',
        'отдельные мото-места', 'отдельные мотоместа',
        'индивидуальные мото-места', 'индивидуальные мотоместа',
        'закрытые мото-места', 'закрытые мотоместа',
        'открытые мото-места', 'открытые мотоместа',
        'мото-места с подогревом', 'мотоместа с подогревом',
        'мото-места с розетками', 'мотоместа с розетками',
        # Оплата и доступ
        'мото-места платные', 'мотоместа платные',
        'мото-места бесплатные', 'мотоместа бесплатные',
        'мото-места включены', 'мотоместа включены',
        'мото-места входят в стоимость', 'мотоместа входят в стоимость',
        'доступ к мото-местам', 'доступ к мотоместам',
        'охраняемые мото-места', 'охраняемые мотоместа',
        'видеонаблюдение на мото-местах', 'видеонаблюдение на мотоместах',
        # Дополнительные фразы
        'мото-места для жителей', 'мотоместа для жителей',
        'мото-места для резидентов', 'мотоместа для резидентов',
        'мото-места для гостей', 'мотоместа для гостей',
        'мото-инфраструктура', 'мотоинфраструктура',
        'мото-зона', 'мото-парковочная зона',
        'мото-пространство', 'мото пространство',
    ]
    
    # Ищем предложения с ключевыми словами
    moto_info = extract_sentences_with_keywords(text, moto_keywords, max_sentences=10)
    
    # Если ничего не нашли - пробуем найти контекст вокруг ключевых слов
    if not moto_info:
        for keyword in moto_keywords:
            if keyword_in_text(keyword, text.lower()):
                idx = find_keyword_in_text(keyword, text.lower())
                start = max(0, idx - 60)
                end = min(len(text), idx + len(keyword) + 120)
                context = text[start:end].strip()
                if context and len(context) > 10:
                    moto_info = context
                    break
    
    info['Наличие мото-мест'] = moto_info

    # Применяем пост-обработку
    info['Наличие мото-мест'] = post_process_text(
        info['Наличие мото-мест'], 
        moto_keywords, 
        max_sentences=15
    )
    
    # ============ КЛАДОВКИ ============
    
    # Список ключевых слов для поиска кладовок (все возможные формы)
    storage_keywords = [
        # Кладовки (все падежи)
        'кладовк', 'кладовых', 'кладовые', 'кладовая', 'кладовок',
        'кладовки', 'кладовой', 'кладовым', 'кладовыми', 'кладов',
        # Келлеры (все падежи)
        'келлер', 'келлеры', 'келлеров', 'келлерами', 'келлерах',
        # Английский вариант
        'storage',
        # Составные слова
        'кладовое помещение', 'кладовые помещения'
    ]
    
    # Ищем предложения с ключевыми словами
    info['Кладовки'] = extract_sentences_with_keywords(text, storage_keywords, max_sentences=5)
    
    # Если ничего не нашли - пробуем найти контекст вокруг ключевых слов
    if not info['Кладовки']:
        for keyword in storage_keywords:
            if keyword_in_text(keyword, text.lower()):
                idx = find_keyword_in_text(keyword, text.lower())
                start = max(0, idx - 60)
                end = min(len(text), idx + len(keyword) + 120)
                context = text[start:end].strip()
                if context and len(context) > 10:
                    info['Кладовки'] = context
                    break
                        
    # ============ ИНФРАСТРУКТУРА ВНУТРЕННЯЯ ============
    
    # Расширенный список ключевых слов для внутренней инфраструктуры
    infrastructure_inside_keywords = [
        # Школы
        'школ', 'образовательный центр', 'общеобразовательная',
        'школа на', 'школы на', 'СОШ', 'лицей', 'гимназия',
        # Детские сады
        'детский сад', 'дошкольное учреждение', 'ДОУ',
        'частный детский сад', 'муниципальный детский сад',
        'билингвальный детский сад', 'детский развивающий центр',
        # Коммерция на этажах
        'коммерция на', 'коммерческие помещения', 'коммерческих помещений',
        'стрит-ритейл', 'торговый кластер', 'гастро-кластер',
        'коммерция на первом этаже', 'коммерция на 1 этаже',
        'коммерция на 1-м этаже', 'коммерция на 1-5 этажах',
        'коммерческие помещения на 1 и 2 этажах',
        'коммерческие помещения на 1-ом этаже',
        'коммерческие помещения на первых этажах',
        'гастробульвар', 'уличная галерея с колоннадой',
        'зона променада', 'общественная терраса',
        # Фитнес и спорт
        'фитнес', 'фитнес-клуб', 'фитнес-зал', 'фитнес-центр',
        'спортивный комплекс', 'спортивные комплексы',
        'бассейн', 'СПА', 'СПА-зона', 'тренажерный зал',
        'физкультурно-оздоровительный комплекс', 'ФОК',
        'теннисные корты', 'спортивные секции',
        # Кафе и рестораны
        'ресторан', 'рестораны', 'кафе', 'пекарни', 'кофейня',
        'гастрономический кластер', 'видовые рестораны',
        # Магазины и торговля
        'магазин', 'магазины', 'супермаркет', 'супермаркеты',
        'торговые помещения',
        # Медицинские учреждения
        'поликлиника', 'медицинский центр', 'мед.центр',
        'медцентр', 'клиника', 'мед кабинет',
        'детская поликлиника', 'медицинские услуги',
        # Культура и досуг
        'арт-пространство', 'арт-пространства',
        'соседский центр', 'лаунж-зона',
        'игровые зоны в лобби', 'детский плейхаб',
        'общественный центр', 'коворкинг', 'переговорная',
        # Другие объекты
        'яхт клуб', 'марина', 'гавань для яхт',
        'панорамная обзорная галерея',
        'плейхаб', 'деловой центр',
        'студии балета', 'спортивные секции',
        'открытая площадь с кафе и ресторанами',
        'фонтан', 'арт-объекты',
    ]
    
    # Ищем ВСЕ предложения с ключевыми словами для внутренней инфраструктуры
    infrastructure_inside_info = extract_sentences_with_keywords(text, infrastructure_inside_keywords, max_sentences=15)
    
    # Сохраняем информацию о внутренней инфраструктуре
    info['Инфраструктура внутренняя'] = infrastructure_inside_info

    # Применяем пост-обработку
    info['Инфраструктура внутренняя'] = post_process_text(
        info['Инфраструктура внутренняя'], 
        infrastructure_inside_keywords, 
        max_sentences=15
    )

    # ============ ИНФРАСТРУКТУРА В МОП ============
    
    # Расширенный список ключевых слов для инфраструктуры в МОП
    mop_infrastructure_keywords = [
        # Основные термины МОП
        'соседский центр', 'комьюнити центр', 'community центр',
        'клубная гостиная', 'гостиная', 
        # Резиденты
        'клуб резидентов', 'сообщество резидентов', 'пространство резидентов',
        'альянс резидентов', 'база резидентов', 'клубная среда',
        'резидент-хаб', 'резидент хаб', 'площадка для резидентов',
        'резидент-холл', 'резидент холл', 
        'резидент-лаунж', 'резидент лаунж',
        'резиденция', 'резиденции', 'резиденцией',
        # Коворкинг и рабочие зоны
        'коворкинг', 'переговорная', 'переговорные',
        'рабочие кабинеты', 'места для индивидуальной работы',
        'коворкинг зона', 'приватные кабинеты',
        'рабочие места', 'кофе-поинт', 'кофепоинт',
        # Фитнес и спорт
        'фитнес-зал', 'фитнес зал', 'фитнес рум', 'тренажерный зал',
        'зал для йоги', 'йога', 'пилатес', 'спортзал',
        'место для занятия спортом', 'студия пилатеса',
        # Детские зоны
        'детская игровая', 'игровая комната',
        'детская зона', 'игровые зоны в лобби',
        # Культура и досуг
        'кинозал', 'зона для кино', 'проекционный экран',
        'библиотека', 'читальный зал', 'зал для праздников',
        'фуршетная', 'оборудованная кухня', 'кухня', 
        'био камин', 'камин', 'арт-пространство', 'галерея',
        # Ресепшн и сервис
        'ресепшн', 'ресепшен', 'консьерж', 'постамат',
        'зона ожидания', 'стойка ресепшен',
        'помещение для обслуживающего персонала',
        # Технические и вспомогательные
        'помещение УК', 'офис управляющей компании',
        'почтовая комната', 'зона хранения посылок',
        'инвентарная', 'мусорокамера', 'мусорная камера',
        # Специфические термины из списка
        'гранд-лобби', 'лобби', 'холл',
        'зона для кино', 'проекционный экран',
        'возможность аренды площадей',
        'высокоскоростной Wi-Fi', 'Wi-Fi в лобби',
        'общественная терраса',
    ]
    
    # Ищем ВСЕ предложения с ключевыми словами для инфраструктуры в МОП
    mop_infrastructure_info = extract_sentences_with_keywords(text, mop_infrastructure_keywords, max_sentences=15)
    
    info['Инфраструктура в МОП'] = mop_infrastructure_info

    # Применяем пост-обработку
    info['Инфраструктура в МОП'] = post_process_text(
        info['Инфраструктура в МОП'], 
        mop_infrastructure_keywords, 
        max_sentences=15
    )
    
    # ============ ВХОДНАЯ ГРУППА ============
    
    # Расширенный список ключевых слов для входной группы
    entrance_group_keywords = [
        # Лобби и вестибюли
        'гранд-лобби', 'лобби', 'вестибюль', 'галерея-лобби',
        'дизайнерское лобби', 'авторский дизайн лобби',
        'панорамный вестибюль', 'двухсветное лобби',
        'светлое просторное лобби', 'стильный панорамный вестибюль',
        # Входные группы и тамбуры
        'входная группа', 'сквозная входная группа', 'сквозные входные группы',
        'сквозные подъезды', 'сквозная парадная',
        'теплый тамбур', 'тёплый тамбур', 'вход с уровня земли',
        'прозрачные входные группы', 'стеклянные входные группы',
        'входные двери с электроприводами', 'автоматические раздвижные двери',
        'автоматические входные двери',
        # Ресепшн и охрана
        'ресепшн', 'стойка ресепшн', 'зона ресепшн',
        'консьерж', 'консьерж-обслуживание', 'консьерж-сервис',
        'пост охраны', 'комната охраны', 'помещение для охраны',
        'помещение консьержа', 'охрана-консьерж',
        # Зоны ожидания
        'зона ожидания', 'места ожидания', 'мягкая зона ожидания',
        'зоны ожидания со скамьями', 'мягкая мебель премиум-класса',
        'мягкие сиденья', 'зона ожидания с мягкой мебелью',
        'зоны ожидания с мягкой кожаной мебелью',
        'зона ожидания с небольшой группой мягкой мебели',
        'диван', 'диваны', 'кресла', 'мягкая мебель', 'мягкой мебелью',
        'меблировка', 'меблировкой', 'меблиров',
        # Колясочные и велосипедные
        'колясочная', 'колясочные', 'колясочные и велосипедные',
        'совмещенные колясочные и велосипедные',
        'просторные колясочные', 'просторная колясочная',
        'велосипедная', 'велосипедные', 'крепления для велосипедов', 
        'кладовые для инвентаря', 'инвентарная',
        # Гостевые санузлы
        'гостевой с/у', 'гостевой туалет', 'санузел', 'гостевой санузел',
        # Лапомойки
        'лапомойка', 'лапомойки', 'мойка лап',
        'поддоны для мытья колес', 'мокрая зона',
        # Почтовые зоны
        'почтовая комната', 'почтовые ящики', 'зона почтовых ящиков',
        'постамат', 'ситибоксы', 'зона хранения посылок',
        # Отделка и материалы
        'авторский дизайн-проект', 'дизайн-проект', 'дизайнерский интерьер',
        'дизайнерская отделка', 'дизайнерское лобби',
        'натуральный камень', 'мрамор', 'керамогранит', 'травертин',
        'дерево', 'натуральный шпон', 'фактурные панели',
        'керамика', 'декоративная штукатурка', 'металл',
        'клинкерный кирпич', 'фибробетон', 'брис-блоки',
        'крупноформатный керамогранит', 'монохромные натуральные материалы',
        'рельефный камень', 'фито-стены',
        'натуральные растения', 'озеленение в кашпо', 'живые растения',
        # Освещение и декор
        'декоративная подсветка', 'дизайнерская подсветка',
        'дизайнерский свет', 'многоуровневый дизайнерский свет',
        'потолочная подсветка', 'декоративные светильники', 
        'многоярусная люстра', 'картины', 'зеркала на стенах', 
        'панно', 'арт-объекты', 'декоративные элементы',
        # Потолки и конструкции
        'потолок грильятто', 'реечный потолок',
        'высота потолков в лобби', 'потолки',
        'окна высотой в два этажа', 'стеклянное ограждение',
        'прозрачные перегородки',
        # Дополнительные элементы
        'безбарьерная среда', 'безбарьерная среда',
        'теплые полы в тамбуре', 'тёплые полы', 'теплые полы',
        'ковровое покрытие в коридорах', 'точки зарядки для гаджетов',
        'бесшовный Wi-Fi', 'Wi-Fi', 'WI-Fi', 'WI-FI',
        'музыка в лобби', 'минималистичные светильники',
        'биокамин', 'био камин', 'фито-аквариумы',
        'кашпо', 'мозаика', 'зона для прессы',
        'временное хранение колясок',
        'почтовые ящики из розовой нержавеющей стали',
        'противопожарные двери с остеклением',
        'межквартирных коридорах керамогранит',
        'лифтовые зоны как архитектурные центры холлов',
    ]
    
    # Ищем ВСЕ предложения с ключевыми словами для входной группы
    entrance_group_info = extract_sentences_with_keywords(text, entrance_group_keywords, max_sentences=20)
    
    info['Входная группа'] = entrance_group_info

    # Применяем пост-обработку
    info['Входная группа'] = post_process_text(
        info['Входная группа'], 
        entrance_group_keywords, 
        max_sentences=15
    )
    
    # ============ СИСТЕМА БЕЗОПАСНОСТИ ============
    
    # Расширенный список ключевых слов для системы безопасности
    security_keywords = [
        # Охрана и консьерж
        'охрана', 'охраны', 'круглосуточная охрана', 'охрана 24/7',
        'консьерж', 'консьерж-сервис', 'консьерж-обслуживание',
        'помещение консьержа', 'консьерж на ресепшн',
        'пост охраны', 'пункт охраны', 'комната охраны',
        'собственный пункт охраны', 'помещение охраны',
        'круглосуточные службы', 'служба мониторинга',
        # Видеонаблюдение
        'видеонаблюдение', 'круглосуточное видеонаблюдение', 
        'видеонаблюдение 24/7', 'видеонаблюдение на всей территории', 
        'видеонаблюдение на территории', 'наружное видеонаблюдение', 
        'внутреннее видеонаблюдение', 'видеонаблюдение в зданиях',
        'видеонаблюдение в МОП', 'видеонаблюдение в лобби',
        'видеонаблюдение в паркинге', 'видеонаблюдение на парковке',
        'видеонаблюдение в доме', 'видеонаблюдение на каждом этаже', 
        'видеонаблюдение по периметру', 'видеонаблюдение по всему периметру',
        'камеры на входах', 'камеры в лифтах', 'камеры во дворе',
        'видеонаблюдение с сохранением записей',
        'архив видеонаблюдения', 'архив ≥30 суток',
        '100+ камер', 'камеры видео наблюдения',
        'IP-камеры', 'уличные IP-камеры', 'внутренние IP-камеры',
        # Системы контроля доступа (СКУД)
        'СКУД', 'система контроля доступа', 'системы управления доступом',
        'бесключевая система доступа', 'бесключевой доступ',
        'контроль доступа', 'многоуровневая система контроля доступа',
        'турникеты на входе', 'турникеты',
        'закрытая территория', 'закрытый охраняемый двор',
        'двор без машин', 'контролируемый доступ',
        # Домофония и видеодомофоны
        'домофон', 'домофония', 'IP-домофония', 'IP домофония',
        'видеодомофон', 'видеодомофоны',
        'видеодомофон с возможностью подключения к смартфону',
        'цифровой домофон', 'цифровая домофония',
        # Биометрия и распознавание
        'распознавание Face ID', 'Face ID', 'распознавание лиц',
        'система распознавания', 'биометрическое распознавание',
        'биометрия',
        # Пожарная безопасность
        'пожарная сигнализация', 'система пожарной сигнализации',
        'дымоудаление', 'система дымоудаления',
        'противопожарная система', 'пожаротушение',
        'датчики дыма', 'пожарная безопасность',
    ]
    
    # Ищем ВСЕ предложения с ключевыми словами для системы безопасности
    security_info = extract_sentences_with_keywords(text, security_keywords, max_sentences=15)
        
    # Если не нашли по паттернам, пробуем по ключевым словам
    if not security_info:
        for keyword in security_keywords:
            if keyword_in_text(keyword, text.lower()):
                idx = find_keyword_in_text(keyword, text.lower())
                start = max(0, idx - 80)
                end = min(len(text), idx + len(keyword) + 250)
                context = text[start:end].strip()
                if context and len(context) > 10:
                    security_info = context
                    break
    
    info['Система безопасности'] = security_info

    # Применяем пост-обработку
    info['Система безопасности'] = post_process_text(
        info['Система безопасности'], 
        security_keywords, 
        max_sentences=15
    )
    
    # ============ БЛАГОУСТРОЙСТВО, ПРИДОМОВАЯ ТЕРРИТОРИЯ ============
    
    # Расширенный список ключевых слов для благоустройства и придомовой территории
    landscaping_keywords = [
        # Типы территорий и дворов
        'закрытый двор', 'закрытые дворы', 'закрытая территория',
        'двор без машин', 'безмашинный двор', 'двор-парк', 'дворы-парки',
        'приватные дворы', 'приватный двор',
        'сквер', 'двор-сквер', 'дворы-скверы',
        'центральный парк', 'центральный двор', 'сердце парка',
        'двор-сад', 'приватный двор', 'небольшой закрытый двор',
        'зеленый двор', 'двор на стилобате', 'стилобатная часть',
        'общественная терраса', 'открытая терраса', 'видовая палуба',
        'пешеходный бульвар', 'бульвар', 'бульварная зона',
        'променад', 'пешеходный променад', 'прогулочная зона',
        'прогулочные дорожки', 'прогулочные аллеи', 'пешеходные аллеи',
        'набережная', 'собственная набережная', 'благоустроенная набережная',
        'приватная', 'приватный', 'приватные', 'приватное', 'приват',
        'только для жителей', 'только для резидентов',
        # Озеленение
        'озеленение', 'ландшафтный дизайн', 'ландшафтное зонирование',
        'авторское благоустройство', 'современный ландшафтный дизайн',
        'индивидуальный проект ландшафтного дизайна',
        'сезонное озеленение', 'всесезонное озеленение',
        'крупномеры', 'крупномерные деревья', 'кустарники',
        'живая изгородь', 'зеленые изгороди',
        'газон', 'английский газон', 'вертикальная посадка газонов',
        'цветы', 'травы', 'многолетние травы',
        'яблони', 'белые яблони', 'розовые яблони', 'яблоневая аллея',
        'сирень', 'черемуха', 'рябина', 'ели', 'лиственницы',
        'туи', 'вишни', 'кашпо', 'мраморные кашпо',
        'бетонные кадки', 'геопластика',
        'пристовольные решетки',
        'пшеничное поле', 'сад камней',
        # Детские площадки
        'детская площадка', 'детские площадки', 'детские игровые площадки',
        'разновозрастные детские площадки', 'игровая зона',
        'игровые зоны разделены по возрастам',
        'детские площадки из эко-материалов', 'эко-материалы',
        'резиновое покрытие', 'мягкое покрытие',
        'песочница', 'песочницы-жалюзи', 'песочник',
        'качели', 'качели-гнездо', 'качели', 'батуты', 'карусель',
        'горки', 'качалка-балансир', 'качалки',
        'игровой комплекс', 'игровые комплексы из натурального дерева',
        'корабль', 'лазалки', 'балансир', 'скалодром',
        'детский общественный огород', 'тактильная тропа',
        # Спортивные площадки
        'спортивная площадка', 'спортивные площадки',
        'воркаут', 'воркаут-комплекс', 'воркаут-зона',
        'воркаут с оборудованием', 'тренажеры',
        'беговые дорожки', 'беговая дорожка', 
        'беговых дорожек', 'беговыми дорожками', 'беговой дорожкой',
        'велодорожки', 'велодорожек', 'велодорожками', 'велодорожка',
        'вело-дорожки', 'вело-дорожек', 'вело-дорожками', 'вело-дорожка',
        'вело дорожки', 'вело дорожек', 'вело дорожками', 'вело дорожка',
        'велосипедная', 'велосипедными ', 'велосипедной',
        'велопарковка', 'велопарковки', 'велопарковок',
        'вело-парковка', 'вело-парковки', 'вело-парковок', 
        'вело парковка', 'вело парковки', 'вело парковок',
        'вело- и беговых дорожек', 'вело- и беговые дорожки',
        'вело- и беговыми дорожками', 'вело- и беговых дорожках',
        'вело- и беговых дорожек',
        'настольный теннис', 'стол для настольного тенниса',
        'площадка для игр с мячом', 'командные игры',
        'панна-футбол', 'скейт-парк', 'площадки для игр с мячом',
        'зона для йоги', 'зоны для йоги', 'йога-зона', 'амфитеатр для йоги',
        'стол для шахмат', 'столы для шахмат', 'шахматы', 'петанк',
        'стол для тенниса', 'теннисный стол',
        'столы для тенниса', 'теннисные столы',
        # Зоны отдыха
        'зона отдыха', 'зоны отдыха', 'лаундж-зона',
        'тихая зона', 'тихий отдых', 'зона тихого отдыха',
        'беседка', 'беседки', 'навес', 'навесы',
        'пергола', 'перголы', 'перголы с подвесными креслами',
        'гамаки', 'подвесные кресла', 'шезлонги', 'лежаки', 'лежанки',
        'скамейки', 'дизайнерские скамьи', 'скамьи-ступени',
        'круглые скамьи', 'лавочки-качели', 
        'уличная мебель', 'мягкая уличная мебель',
        'обеденная группа', 'столы', 'столики',
        'зона для пикников', 'площадки с газоном для пикников',
        'летняя кухня', 'гриль', 'барная стойка',
        'азиатский гриль', 'площадка для гриля',
        'общественные огороды', 'огород',
        'деревянный настил', 'настил',
        'качели', 'качели-гнездо',
        # Водные объекты
        'фонтан', 'фонтаны', 'водопад', 'искусственный ручей',
        'водная гладь', 'пруд', 'ручей',
        # Арт-объекты и декор
        'арт-объект', 'арт-объекты', 'скульптура',
        'фигура', 'бронзовый лев', 'цветочницы',
        'декоративный мостик', 'мостики',
        # Освещение
        'ландшафтная подсветка', 'декоративное освещение',
        'многоуровневая подсветка', 'многоуровневое освещение',
        'архитектурная подсветка', 'мягкое освещение',
        'подсветка газонов', 'подсветка дорожек', 'подсветка беседок',
        'разноуровневое освещение', 'декоративная подсветка',
        # Дополнительные элементы
        'мощение', 'мощение плиткой', 'тротуарная плитка', 'эко-плитка',
        'МАФ', 'малые архитектурные формы',
        'бесплатный Wi-Fi', 'Wi-Fi на территории', 'Wi-Fi во дворе',
        'розетки во дворе', 'USB-розетки',
        'dispenser для dog-пакетов', 'урны',
        'площадка для выгула собак', 'зона выгула собак',
        'тренажеры для собак', 'каретный заезд в паркинг',
        'смотровая площадка', 'трибуны', 'событийная зона', 
        'общественная площадь', 'амфитеатр', 'многоуровневый амфитеатр',
        'летний кинотеатр', 'открытый кинотеатр',
        'иммерсивный маршрут', 'велком-плаза', 'атриум',
        'крытое общественное пространство',
        'мост', 'соединяющий дворы мост', 'пешеходный мост',
        'прозрачный мост',
    ]
    
    # Ищем ВСЕ предложения с ключевыми словами для благоустройства
    landscaping_info = extract_sentences_with_keywords(text, landscaping_keywords, max_sentences=20)
    
    info['Благоустройство, придомовая территория'] = landscaping_info

    # Применяем пост-обработку
    info['Благоустройство, придомовая территория'] = post_process_text(
        info['Благоустройство, придомовая территория'], 
        landscaping_keywords, 
        max_sentences=20
    )
    
    # ============ МУСОРОУДАЛЕНИЕ ============
    
    # Ключевые слова для мусороудаления
    waste_keywords = [
        'мусороудаление', 'мусоропровод', 'мусорная камера',
        'мусоросборная камера', 'мусоросборной камерой',
        'мусорокамера', 'мусорный бак', 'контейнерная площадка',
        'ТКО', 'сбор мусора', 'вывоз мусора', 'мусорная площадка',
        'временное хранение отходов', 'мусорный контейнер',
        'отходы', 'отходов', 'контейнеры', 'контейнер', 'ТКО', 
        'площадка для сбора мусора', 'контейнерная зона', 
        'бункер-накопитель', 'помещение для сбора отходов', 
        'крупногабаритные отходы', 'КГО', 'сортировка мусора', 
        'раздельный сбор', 'вторсырье', 'утилизация отходов'
    ]
    
    # Ищем предложения с ключевыми словами
    waste_info = extract_sentences_with_keywords(text, waste_keywords, max_sentences=5)
    
    # Если ничего не нашли - пробуем найти контекст вокруг ключевых слов
    if not waste_info:
        for keyword in waste_keywords:
            if keyword_in_text(keyword, text.lower()):
                idx = find_keyword_in_text(keyword, text.lower())
                start = max(0, idx - 60)
                end = min(len(text), idx + len(keyword) + 120)
                context = text[start:end].strip()
                if context and len(context) > 10:
                    waste_info = context
                    break
    
    info['Мусороудаление'] = waste_info
    
    # ============ УПРАВЛЯЮЩАЯ КОМПАНИЯ ============
    
    # Ключевые слова для управляющей компании
    uk_keywords = [
        'управляющая компания', 'управляющей компании',
        'собственная УК', 'собственная ук',
        'управдом', 'эксплуатационная компания',
        'сервисная компания', 'обслуживающая организация',
        'управление домом', 'управлять домом', 'управлять домами', 
        'обслуживание дома', 'обслуживающая компания', 'обслуживающей компанией',
    ]
    
    # Ищем предложения с ключевыми словами
    uk_info = extract_sentences_with_keywords(text, uk_keywords, max_sentences=5)
    
    info['Управляющая компания'] = uk_info

    # ============ ДОПОЛНИТЕЛЬНАЯ ОЧИСТКА ПОЛУЧЕННОЙ ИНФОРМАЦИИ И ВЫВОД ============
    
    # Если не нашли информацию по какому-то полю, оставляем пустым
    # Дополнительная очистка всех значений
    for key in info:
        if isinstance(info[key], str):
            # Пропускаем пустые строки
            if not info[key]:
                continue
            # Очищаем от технического мусора
            info[key] = clean_sentence(info[key])
            # Если после очистки строка слишком короткая, очищаем ее
            if len(info[key]) < 5:
                info[key] = ""

    # Применение функции доп очистки финального текста
    info = clean_all_fields(info)
    
    return info

##################################################################################################################################################

# ============ ФУНКЦИЯ ДЛЯ ОБРАБОТКИ EXCEL-ФАЙЛА С КВАРТИРОГРАФИЕЙ ============

def extract_statistics_from_excel(file):
    """
    Обрабатывает Excel-файл с данными о квартирах, машино-местах, кладовках и МОП
    """
    try:
        if not openpyxl:
            return {"Статус": "Ошибка: openpyxl не установлен"}
        
        # Загружаем файл
        workbook = openpyxl.load_workbook(file, data_only=True)
        
        # Получаем листы
        sheet_names = workbook.sheetnames
        
        # Определяем, какой лист содержит квартирографию, а какой МОП
        sheet_apartments = None
        sheet_mop = None
        
        for name in sheet_names:
            if 'квартирография' in name.lower() or 'корпус' in name.lower() or 'жилые' in name.lower():
                sheet_apartments = workbook[name]
            elif 'моп' in name.lower() or 'общественные' in name.lower() or 'обществен' in name.lower():
                sheet_mop = workbook[name]
        
        # Если не нашли по названиям, берем первый лист как квартирографию, второй как МОП
        if sheet_apartments is None and len(sheet_names) > 0:
            sheet_apartments = workbook[sheet_names[0]]
        if sheet_mop is None and len(sheet_names) > 1:
            sheet_mop = workbook[sheet_names[1]]
        
        # --- ОБРАБОТКА ЛИСТА С КВАРТИРОГРАФИЕЙ ---
        
        # Собираем данные о квартирах
        apartments = []
        non_residential = []  # Для нежилых помещений
        storage_data = []     # Для кладовок
        parking_data = []     # Для машино-мест
        
        # Определяем заголовки на листе квартирографии
        headers = []
        if sheet_apartments:
            for col in range(1, sheet_apartments.max_column + 1):
                cell_value = sheet_apartments.cell(row=1, column=col).value
                if cell_value:
                    headers.append(str(cell_value).strip())
                else:
                    headers.append(f"Column_{col}")
            
            # Ищем индексы нужных колонок
            col_indices = {
                'условный_номер': None,
                'назначение': None,
                'этаж': None,
                'подъезд': None,
                'общая_площадь': None,
                'количество_комнат': None,
                'жилая_площадь': None,
                'высота_потолков': None
            }
            
            # Определяем возможные названия колонок
            possible_names = {
                'условный_номер': ['условный номер', 'номер', 'id', 'квартира', 'условный'],
                'назначение': ['назначение', 'тип помещения', 'тип'],
                'этаж': ['этаж', 'этаж расположения', 'floor'],
                'подъезд': ['подъезд', 'секция', 'подъезд/секция'],
                'общая_площадь': ['общая площадь', 'площадь общая', 'общая', 'площадь'],
                'количество_комнат': ['количество комнат', 'комнат', 'комнаты', 'кол-во комнат'],
                'жилая_площадь': ['жилая площадь', 'площадь жилая'],
                'высота_потолков': ['высота потолков', 'высота', 'потолки']
            }
            
            for idx, header in enumerate(headers):
                header_lower = header.lower()
                for key, names in possible_names.items():
                    if col_indices[key] is None:
                        for name in names:
                            if name in header_lower:
                                col_indices[key] = idx
                                break
            
            # Если не нашли все колонки, пробуем найти по номерам
            if col_indices['условный_номер'] is None:
                col_indices['условный_номер'] = 0
            if col_indices['назначение'] is None:
                col_indices['назначение'] = 1
            if col_indices['этаж'] is None:
                col_indices['этаж'] = 2
            if col_indices['подъезд'] is None:
                col_indices['подъезд'] = 3
            if col_indices['общая_площадь'] is None:
                col_indices['общая_площадь'] = 4
            if col_indices['количество_комнат'] is None:
                col_indices['количество_комнат'] = 5
            if col_indices['жилая_площадь'] is None:
                col_indices['жилая_площадь'] = 6
            if col_indices['высота_потолков'] is None:
                col_indices['высота_потолков'] = 7
            
            # Собираем данные
            for row in range(2, sheet_apartments.max_row + 1):
                try:
                    назначение = sheet_apartments.cell(row=row, column=col_indices['назначение'] + 1).value
                    if назначение:
                        назначение_str = str(назначение).strip().lower()
                        
                        # Обрабатываем квартиры
                        if 'квартира' in назначение_str or 'апартамент' in назначение_str:
                            условный_номер = sheet_apartments.cell(row=row, column=col_indices['условный_номер'] + 1).value
                            этаж = sheet_apartments.cell(row=row, column=col_indices['этаж'] + 1).value
                            подъезд = sheet_apartments.cell(row=row, column=col_indices['подъезд'] + 1).value
                            общая_площадь = sheet_apartments.cell(row=row, column=col_indices['общая_площадь'] + 1).value
                            количество_комнат = sheet_apartments.cell(row=row, column=col_indices['количество_комнат'] + 1).value
                            жилая_площадь = sheet_apartments.cell(row=row, column=col_indices['жилая_площадь'] + 1).value
                            высота_потолков = sheet_apartments.cell(row=row, column=col_indices['высота_потолков'] + 1).value
                            
                            # Преобразуем значения
                            try:
                                этаж = int(этаж) if этаж else None
                            except:
                                этаж = None
                            
                            try:
                                общая_площадь = float(общая_площадь) if общая_площадь else None
                            except:
                                общая_площадь = None
                            
                            try:
                                количество_комнат = int(количество_комнат) if количество_комнат else None
                            except:
                                количество_комнат = None
                            
                            try:
                                высота_потолков = float(высота_потолков) if высота_потолков else None
                            except:
                                высота_потолков = None
                            
                            if условный_номер and этаж is not None and общая_площадь is not None:
                                apartments.append({
                                    'условный_номер': str(условный_номер),
                                    'назначение': str(назначение),
                                    'этаж': этаж,
                                    'подъезд': str(подъезд) if подъезд else None,
                                    'общая_площадь': общая_площадь,
                                    'количество_комнат': количество_комнат,
                                    'жилая_площадь': жилая_площадь,
                                    'высота_потолков': высота_потолков
                                })
                        
                        # Обрабатываем нежилые помещения (коммерция)
                        elif 'нежилое' in назначение_str:
                            этаж = sheet_apartments.cell(row=row, column=col_indices['этаж'] + 1).value
                            общая_площадь = sheet_apartments.cell(row=row, column=col_indices['общая_площадь'] + 1).value
                            try:
                                этаж = int(этаж) if этаж else None
                            except:
                                этаж = None
                            try:
                                общая_площадь = float(общая_площадь) if общая_площадь else None
                            except:
                                общая_площадь = None
                            if этаж == 1 and общая_площадь:
                                non_residential.append(общая_площадь)
                        
                        # Обрабатываем кладовки
                        elif 'кладовая' in назначение_str or 'келлер' in назначение_str:
                            этаж = sheet_apartments.cell(row=row, column=col_indices['этаж'] + 1).value
                            общая_площадь = sheet_apartments.cell(row=row, column=col_indices['общая_площадь'] + 1).value
                            try:
                                этаж = int(этаж) if этаж else None
                            except:
                                этаж = None
                            try:
                                общая_площадь = float(общая_площадь) if общая_площадь else None
                            except:
                                общая_площадь = None
                            if общая_площадь:
                                storage_data.append({
                                    'этаж': этаж,
                                    'площадь': общая_площадь
                                })
                        
                        # Обрабатываем машино-места
                        elif 'машино-место' in назначение_str or 'м/м' in назначение_str or 'машиноместо' in назначение_str:
                            этаж = sheet_apartments.cell(row=row, column=col_indices['этаж'] + 1).value
                            общая_площадь = sheet_apartments.cell(row=row, column=col_indices['общая_площадь'] + 1).value
                            try:
                                # Обрабатываем отрицательные этажи (например, "-2")
                                if isinstance(этаж, str):
                                    этаж = int(этаж.strip())
                                else:
                                    этаж = int(этаж) if этаж is not None else None
                            except:
                                этаж = None
                            try:
                                общая_площадь = float(общая_площадь) if общая_площадь is not None else None
                            except:
                                общая_площадь = None
                            if общая_площадь is not None:
                                parking_data.append({
                                    'этаж': этаж,
                                    'площадь': общая_площадь
                                })
                        
                except Exception as e:
                    # Пропускаем строки с ошибками
                    continue
        
        # --- ОБРАБОТКА ЛИСТА С МОП ---
        
        mop_data = {
            'лобби_площади': [],
            'входная_группа': []
        }
        
        if sheet_mop:
            # Определяем заголовки на листе МОП
            mop_headers = []
            for col in range(1, sheet_mop.max_column + 1):
                cell_value = sheet_mop.cell(row=1, column=col).value
                if cell_value:
                    mop_headers.append(str(cell_value).strip())
                else:
                    mop_headers.append(f"Column_{col}")
            
            # Ищем индексы нужных колонок
            mop_col_indices = {
                'номер': None,
                'вид_помещения': None,
                'этаж': None,
                'назначение': None,
                'площадь': None
            }
            
            # Определяем возможные названия колонок
            mop_possible_names = {
                'номер': ['№ п/п', 'номер', 'п/п', '№', 'n/n'],
                'вид_помещения': ['вид помещения', 'тип помещения', 'вид'],
                'этаж': ['этаж', 'этаж расположения', 'floor', 'этаж расположения помещения'],
                'назначение': ['назначение', 'назначение помещения', 'тип', 'описание места'],
                'площадь': ['площадь', 'общая площадь', 'кв.м', 'кв', 'площадь (кв.м)']
            }
            
            for idx, header in enumerate(mop_headers):
                header_lower = header.lower()
                for key, names in mop_possible_names.items():
                    if mop_col_indices[key] is None:
                        for name in names:
                            if name in header_lower:
                                mop_col_indices[key] = idx
                                break
            
            # Если не нашли по названиям, используем позиции (0-номер, 1-вид, 2-этаж, 3-назначение, 4-площадь)
            if mop_col_indices['номер'] is None:
                mop_col_indices['номер'] = 0
            if mop_col_indices['вид_помещения'] is None:
                mop_col_indices['вид_помещения'] = 1
            if mop_col_indices['этаж'] is None:
                mop_col_indices['этаж'] = 2
            if mop_col_indices['назначение'] is None:
                mop_col_indices['назначение'] = 3
            if mop_col_indices['площадь'] is None:
                mop_col_indices['площадь'] = 4
            
            # Собираем данные о МОП
            mop_data = {
                'лобби_площади': [],
                'входная_группа': []
            }
            
            for row in range(2, sheet_mop.max_row + 1):
                try:
                    номер = sheet_mop.cell(row=row, column=mop_col_indices['номер'] + 1).value
                    вид_помещения = sheet_mop.cell(row=row, column=mop_col_indices['вид_помещения'] + 1).value
                    этаж = sheet_mop.cell(row=row, column=mop_col_indices['этаж'] + 1).value
                    назначение = sheet_mop.cell(row=row, column=mop_col_indices['назначение'] + 1).value
                    площадь = sheet_mop.cell(row=row, column=mop_col_indices['площадь'] + 1).value
                    
                    # Преобразуем площадь
                    if площадь:
                        try:
                            площадь = float(площадь)
                        except:
                            площадь = None
                    
                    # Собираем информацию о лобби/вестибюлях
                    # Проверяем и вид помещения, и назначение
                    текст_для_поиска = ""
                    if вид_помещения:
                        текст_для_поиска += str(вид_помещения).lower() + " "
                    if назначение:
                        текст_для_поиска += str(назначение).lower()
                    
                    if ('вестибюль' in текст_для_поиска or 
                        'лобби' in текст_для_поиска or
                        'холл' in текст_для_поиска
                       ):
                        if площадь:
                            mop_data['лобби_площади'].append(площадь)
                    
                    # Собираем информацию о входной группе
                    if ('колясочная' in текст_для_поиска or
                        'колясочные' in текст_для_поиска or
                        'велосипед' in текст_для_поиска or
                        'помещение хранения велосипедов' in текст_для_поиска or
                        'инвентар' in текст_для_поиска or
                        'кладовые' in текст_для_поиска or
                        'кладовая' in текст_для_поиска or
                        'помещение хранения уборочного инвентаря' in текст_для_поиска or
                        'лапомойка' in текст_для_поиска or
                        'мойка лап' in текст_для_поиска or
                        'лап' in текст_для_поиска or
                        'санузел' in текст_для_поиска or
                        'сан.узел' in текст_для_поиска or
                        'с/у' in текст_для_поиска or
                        'гостевой санузел' in текст_для_поиска or
                        'гостевой с/у' in текст_для_поиска or
                        'помещения ук' in текст_для_поиска or
                        'помещение ук' in текст_для_поиска or
                        'мусорокамера' in текст_для_поиска or
                        'мусорная камера' in текст_для_поиска or
                        'мусоросборная камера' in текст_для_поиска or
                        'переговорная' in текст_для_поиска or
                        'зона хранения посылок' in текст_для_поиска or
                        'почтовая комната' in текст_для_поиска or
                        'почтовая' in текст_для_поиска or
                        'офис управляющей компании' in текст_для_поиска or
                        'соседский центр' in текст_для_поиска or
                        'помещение общего пользования' in текст_для_поиска or
                        'коворкинг' in текст_для_поиска or
                        'терраса' in текст_для_поиска or
                        'охран' in текст_для_поиска or
                        'охрана' in текст_для_поиска or
                        'пост охраны' in текст_для_поиска or
                        'помещение охраны' in текст_для_поиска or
                        'ресепшн' in текст_для_поиска or
                        'зона ресепшн' in текст_для_поиска or
                        'консьерж' in текст_для_поиска or
                        'помещение консьержа' in текст_для_поиска or
                        'управляющая компания' in текст_для_поиска or
                        'управляющей' in текст_для_поиска or
                        'обслуживающей компании' in текст_для_поиска or
                        'помещение ук' in текст_для_поиска):
                        if вид_помещения:
                            mop_data['входная_группа'].append(str(вид_помещения))
                        elif назначение:
                            mop_data['входная_группа'].append(str(назначение))
                        
                except Exception as e:
                    continue
        
        # --- ВЫЧИСЛЕНИЕ СТАТИСТИКИ ---
        
        # 1. Этажность (все уникальные варианты высотности по всей таблице)
        # Собираем данные по подъездам из ВСЕХ строк таблицы
        этажи_по_подъездам = {}
        подъезды_все = []
        
        # Собираем ВСЕ этажи для расчета подземных
        все_этажи_полные = set()
        
        # Проходим по всем строкам таблицы (не только квартирам)
        for row in range(2, sheet_apartments.max_row + 1):
            try:
                # Получаем значения из колонок
                назначение = sheet_apartments.cell(row=row, column=col_indices['назначение'] + 1).value
                этаж = sheet_apartments.cell(row=row, column=col_indices['этаж'] + 1).value
                подъезд = sheet_apartments.cell(row=row, column=col_indices['подъезд'] + 1).value
                
                # Пропускаем строки без этажа
                if этаж is None:
                    continue
                    
                # Преобразуем этаж в число
                try:
                    if isinstance(этаж, str):
                        этаж = int(этаж.strip())
                    else:
                        этаж = int(этаж)
                except:
                    continue
                
                # Сохраняем ВСЕ этажи для расчета подземных (включая <= 3)
                все_этажи_полные.add(этаж)
                
                # ФИЛЬТР: пропускаем этажи <= 3 (не попадают в финальный вывод)
                if этаж <= 3:
                    continue
                
                # Определяем подъезд
                подъезд_str = str(подъезд).strip() if подъезд else 'без подъезда'
                подъезды_все.append(подъезд_str)
                
                if подъезд_str not in этажи_по_подъездам:
                    этажи_по_подъездам[подъезд_str] = set()
                
                этажи_по_подъездам[подъезд_str].add(этаж)
                
            except Exception as e:
                continue
        
        # Определяем уникальные подъезды
        уникальные_подъезды = list(set(подъезды_все))
        
        if уникальные_подъезды:
            # Собираем максимальные этажи для каждого подъезда
            макс_этажи = []
            все_этажи = set()
            
            for подъезд in уникальные_подъезды:
                этажи_набора = этажи_по_подъездам.get(подъезд, set())
                if этажи_набора:
                    max_этаж = max(этажи_набора)
                    макс_этажи.append(max_этаж)
                    все_этажи.update(этажи_набора)
            
            # Сортируем все уникальные этажи (только те, что > 3)
            все_этажи_сортированные = sorted(все_этажи)
            
            # Сортируем максимальные значения этажей
            макс_этажи_сортированные = sorted(set(макс_этажи))
            
            # Формируем строку с вариантами высотности
            if макс_этажи_сортированные:
                # Определяем количество подземных этажей из ПОЛНЫХ данных
                подземные_этажи = [e for e in все_этажи_полные if e < 0]
                кол_подземных = abs(min(подземные_этажи)) if подземные_этажи else 0
                
                # Формируем основную часть - все уникальные максимальные этажи (только > 3)
                if len(макс_этажи_сортированные) == 1:
                    этажность = str(макс_этажи_сортированные[0])
                else:
                    этажность = "-".join(str(e) for e in макс_этажи_сортированные)
                
                # Добавляем информацию о подземных этажах
                if кол_подземных > 0:
                    этажность += f" (+{кол_подземных} подзем.)"
            else:
                этажность = "Нет данных"
        else:
            этажность = "Нет данных"
        
        # Сохраняем переменную для дальнейшего использования (только этажи > 3)
        этажи = list(все_этажи) if все_этажи else []
        
        # 2. Количество квартир
        квартиры = [a for a in apartments if 'квартира' in a['назначение'].lower()]
        total_квартир = len(квартиры)
        total_всех = len(apartments)
        
        # 3. Количество квартир на этаже
        # Собираем данные по этажам и подъездам
        этаж_подъезд_квартиры = {}
        
        for a in квартиры:
            этаж = a['этаж']
            подъезд = a['подъезд'] if a['подъезд'] else 'без подъезда'
            
            ключ = (этаж, подъезд)
            if ключ not in этаж_подъезд_квартиры:
                этаж_подъезд_квартиры[ключ] = 0
            этаж_подъезд_квартиры[ключ] += 1
        
        # Группируем по подъездам
        подъезды_этажи = {}
        for (этаж, подъезд), кол_во in этаж_подъезд_квартиры.items():
            if подъезд not in подъезды_этажи:
                подъезды_этажи[подъезд] = {}
            подъезды_этажи[подъезд][этаж] = кол_во
        
        # Формируем результат для каждого подъезда
        результат_подъездов = []
        
        # Сортируем подъезды
        for подъезд in sorted(подъезды_этажи.keys()):
            этажи_данные = подъезды_этажи[подъезд]
            sorted_этажи = sorted(этажи_данные.keys())
            
            # Группируем по диапазонам с одинаковым количеством квартир
            ranges = []
            current_start = sorted_этажи[0]
            current_count = этажи_данные[current_start]
            current_end = current_start
            
            for i in range(1, len(sorted_этажи)):
                этаж = sorted_этажи[i]
                if этаж - current_end == 1 and этажи_данные[этаж] == current_count:
                    current_end = этаж
                else:
                    if current_start == current_end:
                        ranges.append(f"{current_count} ({current_start} этаж)")
                    else:
                        ranges.append(f"{current_count} ({current_start}-{current_end} этаж)")
                    current_start = этаж
                    current_count = этажи_данные[этаж]
                    current_end = этаж
            
            if current_start == current_end:
                ranges.append(f"{current_count} ({current_start} этаж)")
            else:
                ranges.append(f"{current_count} ({current_start}-{current_end} этаж)")
            
            # Формируем строку для подъезда
            if подъезд == 'без подъезда':
                результат_подъездов.append("; ".join(ranges))
            else:
                результат_подъездов.append(f"Подъезд {подъезд}: " + "; ".join(ranges))
        
        # Объединяем все подъезды
        квартиры_на_этаже = "; ".join(результат_подъездов)
        
        # 4. Максимальное количество квартир на этаже по всему проекту
        max_квартир_на_этаже = max(
            [кол_во for этажи_данные in подъезды_этажи.values() for кол_во in этажи_данные.values()]
        ) if подъезды_этажи else 0
        
        # 5. Средняя площадь
        площади = [a['общая_площадь'] for a in apartments if a['общая_площадь'] is not None]
        if площади:
            средняя_площадь = format_number_1(sum(площади) / len(площади))
        else:
            средняя_площадь = 0
        
        # 6. Диапазон площадей
        if площади:
            мин_площадь = min(площади)
            макс_площадь = max(площади)
            диапазон_площадей = f"{format_number_1(мин_площадь)} - {format_number_1(макс_площадь)}"
        else:
            диапазон_площадей = "Нет данных"

        # 7. Вариация по количеству комнат
        # Группируем квартиры по количеству комнат
        комнаты_группы = {}
        for a in квартиры:
            кол_комнат = a['количество_комнат']
            назначение = a['назначение'].lower() if a['назначение'] else ''
            
            # Определяем тип
            # Студия - если в назначении есть "студия" ИЛИ кол_комнат == 0
            if 'студия' in назначение:
                тип = 'Студия'
            elif кол_комнат == 0:
                тип = 'Студия'
            elif кол_комнат is not None and кол_комнат > 0:
                # Если комнат 5 и больше - группируем как "5+комн"
                if кол_комнат >= 5:
                    тип = "5+комн"
                else:
                    тип = f"{кол_комнат}комн"
            else:
                # Если кол_комнат None и нет "студия" в названии - пропускаем
                continue
            
            if тип not in комнаты_группы:
                комнаты_группы[тип] = {
                    'count': 0,
                    'площади': []
                }
            
            комнаты_группы[тип]['count'] += 1
            if a['общая_площадь'] is not None:
                комнаты_группы[тип]['площади'].append(a['общая_площадь'])
        
        # Формируем строку для вариации по комнатам
        вариация_комнаты = []
        total_квартир_для_вариации = sum(g['count'] for g in комнаты_группы.values())
        
        # Сортируем группы: сначала студия, потом по возрастанию количества комнат
        def sort_key(x):
            if x == 'Студия':
                return 0
            elif x == '5+комн':
                return 5  # Ставим после 4комн
            else:
                return int(x.replace('комн', ''))
        
        sorted_типы = sorted(комнаты_группы.keys(), key=sort_key)
        
        for тип in sorted_типы:
            group = комнаты_группы[тип]
            count = group['count']
            percent = round((count / total_квартир_для_вариации * 100), 0) if total_квартир_для_вариации > 0 else 0
            
            if group['площади']:
                мин_пл = min(group['площади'])
                макс_пл = max(group['площади'])
                if мин_пл == макс_пл:
                    диапазон_пл = f"{format_number_1(мин_пл)}"
                else:
                    диапазон_пл = f"{format_number_1(мин_пл)} - {format_number_1(макс_пл)}"
            else:
                диапазон_пл = "Нет данных"
            
            вариация_комнаты.append(f"{тип}: {count} ({int(percent)}%), {диапазон_пл} кв. м")
        
        вариация_комнат = "; ".join(вариация_комнаты) if вариация_комнаты else "Нет данных"
        
        # 8. Квартирография
        intervals = [
            (20, 30), (30, 40), (40, 50), (50, 60), (60, 70),
            (70, 80), (80, 90), (90, 100), (100, 110), (110, 120),
            (120, float('inf'))
        ]
        
        def get_interval(area):
            for low, high in intervals:
                if low <= area < high:
                    if high == float('inf'):
                        return f">{low}"
                    else:
                        return f"{low}-{high}"
            return None
        
        interval_counts = {}
        for a in квартиры:
            if a['общая_площадь'] is not None:
                interval = get_interval(a['общая_площадь'])
                if interval:
                    if interval not in interval_counts:
                        interval_counts[interval] = 0
                    interval_counts[interval] += 1
        
        квартирография_строки = []
        total = sum(interval_counts.values())
        for interval, count in sorted(interval_counts.items(), 
                                     key=lambda x: int(x[0].split('-')[0] if '-' in x[0] else 
                                                      (int(x[0].replace('>', '')) if '>' in x[0] else 0))):
            percent = round((count / total * 100), 0) if total > 0 else 0
            квартирография_строки.append(f"{interval}: {count} ({int(percent)}%)")
        
        квартирография = "; ".join(квартирография_строки)
        
        # 9. Высота потолков (уникальные значения с подписями)
        # Собираем все уникальные значения высоты потолков с привязкой к этажам
        уникальные_высоты = {}
        для_первого_этажа = []
        для_последнего_этажа = []
        для_остальных_этажей = []
        
        # Определяем последний этаж из всех данных (не только квартиры)
        все_этажи_из_таблицы = set()
        for row in range(2, sheet_apartments.max_row + 1):
            try:
                этаж = sheet_apartments.cell(row=row, column=col_indices['этаж'] + 1).value
                if этаж is not None:
                    try:
                        if isinstance(этаж, str):
                            этаж = int(этаж.strip())
                        else:
                            этаж = int(этаж)
                        все_этажи_из_таблицы.add(этаж)
                    except:
                        continue
            except:
                continue
        
        последний_этаж_в_таблице = max(все_этажи_из_таблицы) if все_этажи_из_таблицы else None
        
        # Собираем данные по высоте потолков из всех строк таблицы
        for row in range(2, sheet_apartments.max_row + 1):
            try:
                этаж = sheet_apartments.cell(row=row, column=col_indices['этаж'] + 1).value
                высота = sheet_apartments.cell(row=row, column=col_indices['высота_потолков'] + 1).value
                назначение = sheet_apartments.cell(row=row, column=col_indices['назначение'] + 1).value
                
                if этаж is None or высота is None:
                    continue
                    
                # Преобразуем этаж в число
                try:
                    if isinstance(этаж, str):
                        этаж = int(этаж.strip())
                    else:
                        этаж = int(этаж)
                except:
                    continue
                    
                # Преобразуем высоту в число
                try:
                    высота = float(высота)
                except:
                    continue
                    
                # Определяем тип этажа
                is_first_floor = (этаж == 1)
                is_last_floor = (этаж == последний_этаж_в_таблице)
                
                # Определяем, есть ли на этаже коммерция
                has_commercial = False
                has_residential = False
                
                if назначение:
                    назначение_str = str(назначение).lower()
                    if 'нежилое' in назначение_str or 'коммерция' in назначение_str:
                        has_commercial = True
                    if 'квартира' in назначение_str or 'апартамент' in назначение_str:
                        has_residential = True
                
                # Сохраняем информацию о высоте
                if is_first_floor:
                    # Для первого этажа сохраняем с информацией о типе
                    if has_commercial and has_residential:
                        тип_этажа = "жилой + коммерция"
                    elif has_commercial:
                        тип_этажа = "коммерция"
                    else:
                        тип_этажа = "жилой"
                    для_первого_этажа.append((высота, тип_этажа))
                elif is_last_floor and not is_first_floor:
                    # Для последнего этажа (если он не совпадает с первым)
                    для_последнего_этажа.append(высота)
                else:
                    # Для остальных этажей
                    для_остальных_этажей.append(высота)
                    
            except Exception as e:
                continue
        
        # Формируем строку с уникальными значениями высот
        части_высоты = []
        
        # a. Основные значения (для остальных этажей)
        if для_остальных_этажей:
            уникальные_остальные = sorted(set(для_остальных_этажей))
            if len(уникальные_остальные) == 1:
                части_высоты.append(format_number_2(уникальные_остальные[0]))
            else:
                # Сортируем и объединяем через запятую
                части_высоты.append(" - ".join(f"{format_number_2(h)}" for h in уникальные_остальные))
        
        # b. Первый этаж (если есть данные, ТОЛЬКО ЖИЛЫЕ)
        if для_первого_этажа:
            # Фильтруем только жилые данные
            жилые_данные_первого = [(высота, тип) for высота, тип in для_первого_этажа if тип == "жилой"]
            
            if жилые_данные_первого:
                # Получаем уникальные высоты для первого этажа (только жилые)
                уникальные_первого = {}
                for высота, тип in жилые_данные_первого:
                    if высота not in уникальные_первого:
                        уникальные_первого[высота] = set()
                    уникальные_первого[высота].add(тип)
                
                for высота, типы in sorted(уникальные_первого.items()):
                    # Для жилых данных всегда будет "жилой"
                    части_высоты.append(f"{format_number_2(высота)} (1 этаж, жилой)")
        
        # c. Последний этаж (если есть данные и он не совпадает с первым)
        if для_последнего_этажа and последний_этаж_в_таблице != 1:
            уникальные_последние = sorted(set(для_последнего_этажа))
            for высота in уникальные_последние:
                части_высоты.append(f"{format_number_2(высота)} (последний этаж)")
        
        # Формируем итоговую строку
        if части_высоты:
            высота_потолков_str = "; ".join(части_высоты) + " м"
        else:
            высота_потолков_str = "Нет данных"
        
        # 10. Высота потолков первого этажа (отдельное поле)
        if для_первого_этажа:
            # Получаем уникальные высоты для первого этажа
            уникальные_первого_высоты = sorted(set(h for h, _ in для_первого_этажа))
            
            if len(уникальные_первого_высоты) == 1:
                высота_первого_этажа = f"{format_number_2(уникальные_первого_высоты[0])} м"
            else:
                высота_первого_этажа = " - ".join(f"{format_number_2(h)} м" for h in уникальные_первого_высоты)
            
            # Добавляем информацию о типах помещений на первом этаже
            типы_первого = set()
            for _, тип in для_первого_этажа:
                типы_первого.add(тип)
            
            if len(типы_первого) == 1:
                высота_первого_этажа += f" ({list(типы_первого)[0]})"
            elif len(типы_первого) > 1:
                высота_первого_этажа += " (смешанный: " + ", ".join(типы_первого) + ")"
        else:
            высота_первого_этажа = "Нет данных"
        
        # 11. Высота потолков последнего этажа (отдельное поле)
        if для_последнего_этажа and последний_этаж_в_таблице != 1:
            уникальные_последние_высоты = sorted(set(для_последнего_этажа))
            if len(уникальные_последние_высоты) == 1:
                высота_последнего_этажа = f"{format_number_2(уникальные_последние_высоты[0])} м"
            else:
                высота_последнего_этажа = ", ".join(f"{format_number_2(h)} м" for h in уникальные_последние_высоты)
        else:
            высота_последнего_этажа = "Нет данных"
        
        # 12. Паркинг (определяем тип)
        parking_этажи = set()
        for p in parking_data:
            if p['этаж'] is not None:
                parking_этажи.add(p['этаж'])
        
        if parking_этажи:
            has_underground = any(e < 0 for e in parking_этажи)
            has_first_floor = any(e == 1 for e in parking_этажи)
            has_above_ground = any(e > 1 for e in parking_этажи)
            
            # Логика определения типа паркинга
            if has_underground and not has_first_floor and not has_above_ground:
                parking_type = "Подземный"
            elif has_first_floor and not has_underground and not has_above_ground:
                parking_type = "Паркинг в стилобате"
            elif has_above_ground and not has_underground and not has_first_floor:
                parking_type = "Наземный организованный"
            elif has_underground and (has_first_floor or has_above_ground):
                parking_type = "Подземный + Паркинг в стилобате"
            elif has_first_floor and has_above_ground:
                parking_type = "Паркинг в стилобате + наземный"
            elif has_underground and has_first_floor and has_above_ground:
                parking_type = "Смешанный (подземный + стилобат + наземный)"
            else:
                parking_type = "Смешанный"
        else:
            parking_type = "Не указан"
        
        # Сохраняем количество этажей для отладки
        parking_этажи_строка = ", ".join(str(e) for e in sorted(parking_этажи)) if parking_этажи else "нет"
        
        # 13. Количество машино-мест
        parking_площади = [p['площадь'] for p in parking_data if p['площадь'] is not None]
        total_parking = len(parking_площади)
        if parking_площади:
            средняя_площадь_м_м = round(sum(parking_площади) / len(parking_площади), 1)
            кол_во_м_м = f"{total_parking} м/м, ср. пл - {format_number_1(средняя_площадь_м_м)} кв. м"
        else:
            кол_во_м_м = f"{total_parking} м/м"
        
        # 14. Коэффициент обеспеченности м/м
        if total_квартир > 0:
            обеспеченность_м_м = format_number_1(total_parking / total_квартир)
        else:
            обеспеченность_м_м = 0
        
        # 15. Кладовки
        if storage_data:
            storage_этажи = set()
            for s in storage_data:
                if s['этаж'] is not None:
                    storage_этажи.add(s['этаж'])
            
            storage_площади = [s['площадь'] for s in storage_data if s['площадь'] is not None]
            total_storage = len(storage_площади)
            средняя_площадь_кладовки = round(sum(storage_площади) / len(storage_площади), 1) if storage_площади else 0
            
            storage_этажи_str = []
            for e in sorted(storage_этажи):
                if e < 0:
                    storage_этажи_str.append(f"{e} этаж (подземный)")
                else:
                    storage_этажи_str.append(f"{e} этаж")
            
            if storage_этажи_str:
                кладовки_str = f"{total_storage} шт. (в {', '.join(storage_этажи_str)}, ср. пл - {format_number_1(средняя_площадь_кладовки)} кв. м)"
            else:
                кладовки_str = f"{total_storage} шт. (ср. пл - {format_number_1(средняя_площадь_кладовки)} кв. м)"
        else:
            кладовки_str = "Нет данных"
        
        # 16. Коэффициент обеспеченности кладовыми
        if total_квартир > 0:
            обеспеченность_кладовками = format_number_2(total_storage / total_квартир) if storage_data else 0
        else:
            обеспеченность_кладовками = 0
        
        # 17. Входная группа (из МОП)
        входная_группа = "Нет данных"
        if mop_data['входная_группа']:
            # Убираем дубликаты и объединяем
            unique_entries = list(set(mop_data['входная_группа']))
            входная_группа = "; ".join(unique_entries)
        
        # 18. Площадь лобби
        площадь_лобби = "Нет данных"
        if mop_data['лобби_площади']:
            if len(mop_data['лобби_площади']) == 1:
                площадь_лобби = f"{format_number_1(mop_data['лобби_площади'][0])} кв. м"
            else:
                мин_лобби = min(mop_data['лобби_площади'])
                макс_лобби = max(mop_data['лобби_площади'])
                площадь_лобби = f"{format_number_1(мин_лобби)} - {format_number_1(макс_лобби)} кв. м"
        
        # Формируем результат
        result = {
            'Этажность (мин - макс)': этажность,
            'Количество квартир/апартаментов, шт. (общее кол-во)': total_всех,
            'Количество квартир на этаже': квартиры_на_этаже,
            'Максимальное количество квартир на этаже': max_квартир_на_этаже,
            'Средняя площадь, кв.м': средняя_площадь,
            'Диапазон площадей, мин-макс, кв.м': диапазон_площадей,
            'Вариация по кол-ву комнат': вариация_комнат,
            'Квартирография (диапазон / шт. / %)': квартирография,
            'Высота потолков, м (все варианты - типовой и уникальные)': высота_потолков_str,
            'Высота потолков первого этажа, м': высота_первого_этажа,
            'Высота потолков последнего этажа, м': высота_последнего_этажа,
            'Паркинг': parking_type,
            'Кол-во м/м, шт': кол_во_м_м,
            'Коэффициент обеспеченности м/м': обеспеченность_м_м,
            'Кладовки/келлеры, наличие, этаж, площади': кладовки_str,
            'Коэффициент обеспеченности кладовыми': обеспеченность_кладовками,
            'Входная группа': входная_группа,
            'Площадь лобби, кв.м': площадь_лобби,
            'Статус': 'Успешно'
        }
        
        return result
        
    except Exception as e:
        return {
            'Статус': f'Ошибка обработки: {str(e)}'
        }

##################################################################################################################################################

# Функция для обработки сайта
def process_website(url):
    with st.spinner(f"Обработка сайта: {url}"):
        html_content = get_website_text(
            url,
            force_js=force_js_rendering,
            expand_popups=expand_detail_popups_enabled,
            visible_browser=visible_browser_enabled,
        )

        text_content = extract_text_from_html(html_content) if html_content else ""

        if debug_mode_enabled:
            with st.expander(f"Диагностика: {url}", expanded=True):
                st.write(f"**Движок рендеринга:** {_debug_info.get('engine', 'не JS - хватило обычного запроса' if not _debug_info.get('used_js_rendering') else 'неизвестно')}")
                if _debug_info.get('fatal_error'):
                    st.error(f"Ошибка при рендеринге: {_debug_info['fatal_error']}")
                st.write(f"- Длина HTML от обычного запроса (без JS): {_debug_info.get('requests_only_html_len', 0)} симв.")
                st.write(f"- Понадобился JS-рендеринг: {'да' if _debug_info.get('used_js_rendering') else 'нет'}")
                if 'selenium_candidates_found' in _debug_info:
                    st.write(f"- Selenium: найдено кликабельных элементов: {_debug_info.get('selenium_candidates_found', 0)}, "
                             f"успешно кликнуто: {_debug_info.get('selenium_clicks_successful', 0)}")
                if 'selenium_network_json_responses_parsed' in _debug_info:
                    st.write(f"- Selenium: журнал сети содержит записей: {_debug_info.get('selenium_performance_log_entries', 0)}, "
                             f"из них JSON-ответов: {_debug_info.get('selenium_network_json_mime_responses', 0)}, "
                             f"успешно разобрано как JSON: {_debug_info.get('selenium_network_json_responses_parsed', 0)}, "
                             f"найдено текстов в них: {_debug_info.get('selenium_network_texts_found', 0)}")
                if 'selenium_performance_log_error' in _debug_info:
                    st.warning(f"Не удалось получить журнал сети Selenium: {_debug_info['selenium_performance_log_error']}")
                if 'playwright_candidates_found' in _debug_info:
                    st.write(f"- Playwright: найдено кликабельных элементов: {_debug_info.get('playwright_candidates_found', 0)}, "
                             f"успешно кликнуто: {_debug_info.get('playwright_clicks_successful', 0)}")
                if 'playwright_network_json_responses_seen' in _debug_info:
                    st.write(f"- Playwright: пойманных JSON-ответов: {_debug_info.get('playwright_network_json_responses_seen', 0)}, "
                             f"успешно разобрано: {_debug_info.get('playwright_network_json_responses_parsed', 0)}, "
                             f"найдено текстов в них: {_debug_info.get('playwright_network_texts_found', 0)}")
                if 'stealth_applied' in _debug_info:
                    st.write(f"- Stealth-маскировка применена: {'да' if _debug_info.get('stealth_applied') else 'нет'}")
                if _debug_info.get('stealth_error'):
                    st.warning(f"Не удалось применить stealth: {_debug_info['stealth_error']}")
                if 'visible_browser_used' in _debug_info:
                    st.write(f"- Браузер запущен в видимом режиме (не headless): "
                             f"{'да' if _debug_info.get('visible_browser_used') else 'нет'}")

                # Список найденных JSON API-эндпоинтов сайта - самое полезное
                # для дальнейшей оптимизации: если тут виден эндпоинт с
                # характеристиками ЖК, к нему можно обращаться напрямую через
                # requests в следующий раз, вообще без запуска браузера.
                endpoints = _debug_info.get('playwright_network_json_endpoints') or []
                if endpoints:
                    st.write(f"**Найдено JSON API-эндпоинтов: {len(endpoints)}**")
                    for i, ep in enumerate(endpoints):
                        st.markdown(f"`{ep['method']}` `{ep['status']}` — `{ep['url']}`")
                        st.caption(ep['shape'])
                        try:
                            import json as _json
                            st.download_button(
                                "📥 Скачать этот JSON-ответ",
                                data=_json.dumps(ep['raw_json'], ensure_ascii=False, indent=2),
                                file_name=f"endpoint_{i}.json",
                                mime="application/json",
                                key=f"dbg_endpoint_{url}_{i}"
                            )
                        except Exception:
                            pass

                st.write(f"- Итоговая длина HTML после всей обработки: {_debug_info.get('final_html_len', 0)} симв.")
                st.write(f"- Итоговая длина ЧИСТОГО ТЕКСТА (то, что реально идёт в поиск по ключевым словам): {len(text_content)} симв.")

                if html_content:
                    st.download_button(
                        "📥 Скачать сырой HTML (для диагностики)",
                        data=html_content,
                        file_name="debug_raw.html",
                        mime="text/html",
                        key=f"dbg_html_{url}"
                    )
                if text_content:
                    st.download_button(
                        "📥 Скачать очищенный текст (то, что видит парсер)",
                        data=text_content,
                        file_name="debug_text.txt",
                        mime="text/plain",
                        key=f"dbg_text_{url}"
                    )

        if html_content:
            info = extract_info_from_text(text_content, f"Сайт: {url}")
            return info
        else:
            return {
                'Источник': f"Сайт: {url}",
                'Статус': 'Ошибка загрузки'
            }

# Функция для обработки документа
def process_document(file):
    """
    Расширенная функция обработки документов
    Определяет тип документа и применяет соответствующий парсер
    """
    file_extension = os.path.splitext(file.name)[1].lower()
    
    # Проверяем, является ли файл Excel с данными о квартирах
    if file_extension in ['.xlsx', '.xls']:
        # Пробуем обработать как квартирографию
        try:
            result = extract_statistics_from_excel(file)
            result['Источник'] = f"Квартирография: {file.name}"
            return result
        except Exception as e:
            # Если не удалось, пробуем обработать как обычный документ
            pass
    
    # Стандартная обработка документа
    text_content = extract_text_from_document(file)
    
    if text_content and not text_content.startswith('Ошибка'):
        info = extract_info_from_text(text_content, f"Документ: {file.name}")
        return info
    else:
        return {
            'Источник': f"Документ: {file.name}",
            'Статус': text_content if text_content else 'Ошибка обработки'
        }

##################################################################################################################################################

# Основная часть приложения - две вкладки
tab1, tab2 = st.tabs(["🌐 Ссылки на сайты", "📄 Загрузка документов"])

# Вкладка 1: Ссылки
with tab1:
    st.subheader("Введите ссылки на сайты ЖК*")

    st.markdown("""
    ***Крупные сайты, такие как ЦИАН, Авито, а также крупные застройщики (ПИК, Самолет и тп.) блокируют парсинг.**
    """)
    
    urls_input = st.text_area(
        "Введите до 10 ссылок (каждая с новой строки):",
        placeholder="https://example_1.ru/\nhttps://example_2.ru/",
        height=150
    )
    
    if st.button("Обработать сайты", key="process_urls", type="primary"):
        urls = [url.strip() for url in urls_input.split('\n') if url.strip()]
        
        if len(urls) > 10:
            st.error("❌ Превышено максимальное количество ссылок (10)")
        elif len(urls) == 0:
            st.warning("⚠️ Введите хотя бы одну ссылку")
        else:
            processed_urls = []
            for url in urls:
                if not url.startswith(('http://', 'https://')):
                    url = 'https://' + url
                processed_urls.append(url)
            
            progress_bar = st.progress(0)
            status_text = st.empty()
            
            new_results = []
            for i, url in enumerate(processed_urls):
                status_text.text(f"Обработка сайтов {i+1}/{len(processed_urls)}: {url}")
                result = process_website(url)
                new_results.append(result)
                progress_bar.progress((i + 1) / len(processed_urls))
                
                if i < len(processed_urls) - 1:
                    time.sleep(1)
            
            # Добавляем результаты в сессию
            st.session_state.all_results.extend(new_results)
            
            status_text.text("✅ Обработка сайтов завершена!")
            progress_bar.progress(1.0)
            
            st.success(f"✅ Обработано {len(processed_urls)} сайтов. Всего в памяти: {len(st.session_state.all_results)} источников")

# Вкладка 2: Документы
with tab2:
    st.subheader("Загрузите документы с данными о ЖК")
    
    st.markdown("""
    **Поддерживаемые форматы:**
    - PDF (.pdf) - прим.: презентации проектов и тп.
    - Word (.docx) - прим.: типовой ДДУ (Дом.РФ) и тп.
    - Excel (.xlsx, .xls) - **для квартирографии Дом.РФ**
    """)

    st.subheader("**Инструкция для квартирографии Дом.РФ:**")
    
    st.markdown("""
    
    1. Выгрузить файл ПД по проекту с сайта [Дом.РФ](https://xn--80az8a.xn--d1aqf.xn--p1ai/%D0%BD%D0%BE%D0%B2%D0%BE%D1%81%D1%82%D1%80%D0%BE%D0%B9%D0%BA%D0%B8/%D1%81%D1%82%D1%80%D0%BE%D1%8F%D1%89%D0%B8%D0%B5%D1%81%D1%8F/?place=0);
    2. Преобразовать выгруженный файл в формат Excel при помощи конвертера [IlovePDF](https://www.ilovepdf.com/ru/pdf_to_excel) (или других аналогов);
    3. Провести чистку файла, создав в файле два листа:
        - первый лист с таблицей с информацией по квартирографии, коммерции, кладовым и м/м (разделы <span style="color: red; font-weight: bold;">15.2</span> и <span style="color: red; font-weight: bold;">15.3</span> в ПД). **Проверка:** в таблице должно быть 8 столбцов.
        - второй лист с таблицей с данными по МОП (раздел <span style="color: red; font-weight: bold;">16.1</span> в ПД). **Проверка:** в таблице должно быть 5 столбцов.
    4. Загрузить файл.
    """, unsafe_allow_html=True)
    
    uploaded_files = st.file_uploader(
        "Выберите документы для обработки (максимум 10 файлов):",
        type=['pdf', 'docx', 'xlsx', 'xls'],
        accept_multiple_files=True
    )
    
    if uploaded_files and len(uploaded_files) > 10:
        st.error("❌ Превышено максимальное количество файлов (10)")
    elif uploaded_files:
        if st.button("Обработать документы", key="process_docs", type="primary"):
            progress_bar = st.progress(0)
            status_text = st.empty()
            
            new_results = []
            for i, file in enumerate(uploaded_files):
                status_text.text(f"Обработка документов {i+1}/{len(uploaded_files)}: {file.name}")
                # Используем расширенную функцию обработки
                result = process_document(file)
                new_results.append(result)
                progress_bar.progress((i + 1) / len(uploaded_files))
            
            # Добавляем результаты в сессию
            st.session_state.all_results.extend(new_results)
            
            status_text.text("✅ Обработка документов завершена!")
            progress_bar.progress(1.0)
            
            st.success(f"✅ Обработано {len(uploaded_files)} документов. Всего в памяти: {len(st.session_state.all_results)} источников")

# Кнопка для сброса результатов
if st.session_state.all_results:
    col1, col2 = st.columns([3, 1])
    with col1:
        st.info(f"Всего обработано источников: {len(st.session_state.all_results)}")
    with col2:
        if st.button("Очистить все результаты", type="secondary"):
            st.session_state.all_results = []
            st.success("Результаты очищены!")

# СПИСОК ВСЕХ ПОЛЕЙ ДЛЯ ИТОГОВОГО ФАЙЛА
FIELDS_ORDER = [
    'Проект',
    'Этажность (мин - макс)',
    'Количество квартир/апартаментов, шт. (общее кол-во)',
    'Материалы фасада',
    'Несущие конструкции (пан/мон)',
    'Архитектурное бюро',
    'Бюро разработавшее благоустройство',
    'Бюро дизайна лобби',
    'Количество квартир на этаже',
    'Максимальное количество квартир на этаже',
    'Планировка квартир',
    'Наличие уникальных форматов квартир',
    'Средняя площадь, кв.м',
    'Диапазон площадей, мин-макс, кв.м',
    'Вариация по кол-ву комнат',
    'Квартирография (диапазон / шт. / %)',
    'Высота потолков, м (все варианты - типовой и уникальные)',
    'Высота потолков первого этажа, м',
    'Высота потолков последнего этажа, м',
    'Наличие отделки',
    'Наличие меблировки',
    'Шумоизоляция (перечислить где)',
    'Летние помещения',
    'Окна',
    'Типы окон (станд., увелич., панорамное)',
    'Высота подоконника, м',
    'Квартирные двери (материал, марка)',
    'Высота двери в квартиру, м',
    'Вентиляция',
    'Кондиционирование',
    'Отопление',
    'Водоснабжение',
    'Электроснабжение',
    'Лифты, марка',
    'Фишки (доп. инф-ция)',
    'Парковка',
    'Паркинг',
    'Увеличенные машиноместа',
    'Наличие зарядки для электрокара',
    'Кол-во м/м, шт',
    'Коэффициент обеспеченности м/м',
    'Наличие мото-мест',
    'Кладовки',
    'Кладовки/келлеры, наличие, этаж, площади',
    'Коэффициент обеспеченности кладовыми',
    'Инфраструктура',
    'Инфраструктура внутренняя',
    'Инфраструктура в МОП',
    'Входная группа',
    'Система безопасности',
    'Площадь лобби, кв.м',
    'Высота потолка в лобби, м',
    'Благоустройство, придомовая территория',
    'Мусороудаление',
    'Управляющая компания',
    'Источник',
    'Статус'
]

# Кнопка для создания итогового файла
st.markdown("---")
if st.session_state.all_results:
    if st.button("Создать итоговый Excel-файл", type="primary"):
        try:
            # Получаем название проекта из сессии
            project_name = st.session_state.get('project_name', 'Без названия')
            
            # Если название пустое, используем "Без названия"
            if not project_name:
                project_name = "Без названия"
            
            # Очищаем название от недопустимых символов для имени файла
            import re
            clean_project_name = re.sub(r'[<>:"/\\|?*]', '_', project_name)
            # Удаляем лишние пробелы
            clean_project_name = ' '.join(clean_project_name.split())
            
            # Получаем сегодняшнюю дату
            from datetime import datetime
            today_date = datetime.now().strftime("%d.%m.%Y")
            
            # Формируем имя файла
            filename = f"{clean_project_name}_бенчмарк_{today_date}.xlsx"
            
            # Создаем DataFrame из результатов
            df = pd.DataFrame(st.session_state.all_results)
            
            # Используем жестко заданный список полей
            all_columns = FIELDS_ORDER
            
            # Собираем строки данных
            rows_data = []
            for _, result in df.iterrows():
                row_data = {}
                # Заполняем все колонки, которых нет в результате - пустотой
                for col in all_columns:
                    if col in result and pd.notna(result[col]):
                        row_data[col] = result[col]
                    else:
                        row_data[col] = ""
                rows_data.append(row_data)
            
            # Создаем финальный DataFrame
            final_df = pd.DataFrame(rows_data)
            
            # Транспонируем
            transposed_df = final_df.T
            transposed_df.reset_index(inplace=True)
            transposed_df.columns = ['Параметр'] + [f'Источник_{i+1}' for i in range(len(st.session_state.all_results))]
            
            # Показываем результат
            st.subheader("Итоговые результаты")
            st.dataframe(transposed_df, use_container_width=True)
            
            # Скачивание Excel
            output = BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                transposed_df.to_excel(writer, index=False, sheet_name='Результаты')
            
            excel_data = output.getvalue()
            
            # Скачивание с именем файла, содержащим название проекта и дату
            st.download_button(
                label="📥 Скачать итоговый Excel-файл",
                data=excel_data,
                file_name=filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
            
            # Дополнительно скачивание CSV
            csv_filename = f"{clean_project_name}_бенчмарк_{today_date}.csv"
            csv = final_df.to_csv(index=False, encoding='utf-8-sig')
            st.download_button(
                label="📥 Скачать результаты в CSV (исходная структура)",
                data=csv,
                file_name=csv_filename,
                mime="text/csv"
            )
            
            st.success(f"✅ Файл сохранен как: {filename}")
            
        except Exception as e:
            st.error(f"❌ Ошибка при создании файла: {str(e)}")
            st.exception(e)
else:
    st.info("Сначала обработайте сайты или загрузите документы, затем создайте итоговый файл.")

# Инструкция
with st.expander("Инструкция по использованию"):
    st.markdown("""
    ### Как использовать приложение:
    
    1. **Обработка сайтов** - введите до 10 URL-адресов сайтов ЖК;
    2. **Обработка документов** - загрузите до 10 файлов (PDF, DOCX, XLSX);
    3. **Создание итогового файла** - нажмите кнопку для объединения всех данных.
    
    ### Формат данных:
    - Текстовые значения извлекаются автоматически;
    - Все числовые данные по ПД расчитываются автоматически и выводятся в обработанном фиде;
    - Пустые поля означают, что информация не найдена.
    
    ### Требования к документам:
    - Установите библиотеки: `pip install pypdf python-docx openpyxl`
    - Документы должны содержать текстовую информацию
    """)

st.markdown("---")
st.caption("Парсер LEVEL данных по жилым комплексам | @СЮД")