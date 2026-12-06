from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

OUT = Path(__file__).resolve().parent / "Иллюстрации"
OUT.mkdir(parents=True, exist_ok=True)
W, H = 1600, 900
FONT = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
BOLD = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
MONO = "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf"
MONO_BOLD = "/usr/share/fonts/truetype/dejavu/DejaVuSansMono-Bold.ttf"

BG = "#101820"
PANEL = "#18242E"
PANEL2 = "#1F2E3A"
BORDER = "#314452"
TEXT = "#E8F0F5"
MUTED = "#9BB0BD"
TEAL = "#62D6C6"
BLUE = "#7CB7FF"
YELLOW = "#F4C56A"
RED = "#FF8585"
GREEN = "#74D99F"
PURPLE = "#C3A6FF"


def font(size, bold=False, mono=False):
    path = MONO_BOLD if mono and bold else MONO if mono else BOLD if bold else FONT
    return ImageFont.truetype(path, size=size)


def rounded(draw, box, fill, outline=None, radius=18, width=2):
    draw.rounded_rectangle(box, radius=radius, fill=fill, outline=outline, width=width)


def label(draw, xy, text, size=24, color=TEXT, bold=False, mono=False, anchor=None):
    draw.text(xy, text, font=font(size, bold, mono), fill=color, anchor=anchor)


def shell(title, section):
    img = Image.new("RGB", (W, H), BG)
    d = ImageDraw.Draw(img)
    d.rectangle((0, 0, W, 78), fill="#0C1218")
    d.rectangle((0, 76, W, 80), fill=TEAL)
    label(d, (52, 24), title, 28, TEXT, True)
    rounded(d, (W-450, 18, W-52, 58), "#263641", None, 16)
    label(d, (W-251, 38), section.upper(), 18, YELLOW, True, anchor="mm")
    return img, d


def footer(d):
    d.rectangle((0, H-60, W, H), fill="#0C1218")
    d.rectangle((0, H-62, W, H-60), fill=YELLOW)
    label(d, (W//2, H-30), "УЧЕБНАЯ ВИЗУАЛИЗАЦИЯ • НЕ ЯВЛЯЕТСЯ СКРИНШОТОМ ФАКТИЧЕСКОГО ЗАПУСКА", 18, YELLOW, True, anchor="mm")


def draw_project_tree_code():
    img, d = shell("PasswordStrengthChecker • обзор решения", "Макет IDE")
    # Tree panel
    rounded(d, (44, 112, 416, 805), PANEL, BORDER, 18)
    label(d, (72, 142), "ОБЗОР РЕШЕНИЯ", 19, MUTED, True)
    tree = [
        ("▾  PasswordStrengthQualityDemo", TEAL, True),
        ("   ▾  MyApp6", TEXT, True),
        ("      PasswordStrengthChecker.cs", YELLOW, False),
        ("   ▾  MyApp.xUnitTests", TEXT, True),
        ("      PasswordStrengthCheckerTests.cs", MUTED, False),
        ("   ▾  MyApp.NUnitTests", TEXT, True),
        ("      PasswordStrengthCheckerTests.cs", MUTED, False),
        ("   Directory.Build.props", MUTED, False),
        ("   .editorconfig", MUTED, False),
    ]
    y = 196
    for text, color, bold in tree:
        label(d, (68, y), text, 17 if len(text) > 34 else 19, color, bold, mono=True)
        y += 58 if len(text) > 34 else 52
    rounded(d, (72, 742, 384, 784), "#223B3D", None, 13)
    label(d, (228, 763), "ВАРИАНТ 4 • .NET 8", 16, TEAL, True, anchor="mm")

    # Code editor
    rounded(d, (444, 112, 1556, 805), PANEL, BORDER, 18)
    d.rectangle((445, 112, 1555, 162), fill=PANEL2)
    label(d, (476, 136), "PasswordStrengthChecker.cs", 19, TEXT, True, mono=True)
    label(d, (1510, 137), "C#", 16, TEAL, True, anchor="mm")
    code = [
        ("01", "public bool IsStrong(string? password, string context = \"default\")", BLUE),
        ("02", "{", TEXT),
        ("03", "    if (string.IsNullOrEmpty(password))", PURPLE),
        ("04", "        return Complete(context, false);", YELLOW),
        ("05", "    if (password.Length < MinLength)", PURPLE),
        ("06", "        return Complete(context, false);", YELLOW),
        ("07", "    if (!password.Any(char.IsDigit))", PURPLE),
        ("08", "        return Complete(context, false);", YELLOW),
        ("09", "    if (!password.Any(char.IsUpper))", PURPLE),
        ("10", "        return Complete(context, false);", YELLOW),
        ("11", "    if (!password.Any(char.IsLower))", PURPLE),
        ("12", "        return Complete(context, false);", YELLOW),
        ("13", "    return Complete(context, true);", GREEN),
        ("14", "}", TEXT),
        ("15", "", TEXT),
        ("16", "private bool Complete(string context, bool isStrong)", BLUE),
        ("17", "{", TEXT),
        ("18", "    _logger?.LogCheck(context, isStrong);", TEAL),
        ("19", "    return isStrong;", GREEN),
        ("20", "}", TEXT),
    ]
    y = 187
    for number, text, color in code:
        label(d, (480, y), number, 16, "#6F8796", mono=True)
        label(d, (535, y), text, 19, color, mono=True)
        y += 29
    # Highlight changed testing scope
    rounded(d, (470, 790, 1530, 828), "#263641", None, 12)
    label(d, (1000, 809), "Проверки: null • пустая строка • длина • цифра • регистр • аудит", 17, MUTED, anchor="mm")
    footer(d)
    img.save(OUT / "Рисунок_2_1_Структура_проекта.png", quality=95)


def metric_card(d, x, y, w, h, title, value, note, color):
    rounded(d, (x, y, x+w, y+h), PANEL, BORDER, 18)
    label(d, (x+24, y+20), title.upper(), 16, MUTED, True)
    label(d, (x+24, y+56), value, 48, color, True)
    label(d, (x+24, y+h-36), note, 16, MUTED)


def draw_before_dashboard():
    img, d = shell("Анализ покрытия • состояние до расширения", "Демо данные")
    # project path and note
    label(d, (52, 107), "Проект: MyApp6  /  метрика: исполняемые строки и ветви", 18, MUTED)
    metric_card(d, 50, 148, 350, 190, "Покрытие строк", "≈55%", "условная исходная оценка", YELLOW)
    metric_card(d, 425, 148, 350, 190, "Покрытие ветвей", "≈50%", "часть отказов не проверена", YELLOW)
    metric_card(d, 800, 148, 350, 190, "Тестовые запуски", "4", "2 xUnit + 2 NUnit", BLUE)
    metric_card(d, 1175, 148, 375, 190, "Непокрытые пути", "5", "по модели примера", RED)

    rounded(d, (50, 370, 1010, 792), PANEL, BORDER, 18)
    label(d, (80, 397), "СЦЕНАРИИ, КОТОРЫЕ НУЖНО ДОБАВИТЬ", 18, MUTED, True)
    rows = [
        ("null / пустой пароль", "не проверено", RED),
        ("пароль без цифры", "не проверено", RED),
        ("пароль без заглавной буквы", "не проверено", RED),
        ("пароль без строчной буквы", "не проверено", RED),
        ("вызов интерфейса аудита через mock", "не проверено", RED),
    ]
    y = 452
    for title, state, color in rows:
        d.line((80, y+39, 978, y+39), fill=BORDER, width=1)
        label(d, (88, y), title, 20, TEXT)
        rounded(d, (755, y-2, 960, y+30), "#3C2E2E", None, 12)
        label(d, (857, y+14), state, 14, color, True, anchor="mm")
        y += 61

    rounded(d, (1040, 370, 1550, 792), PANEL, BORDER, 18)
    label(d, (1070, 397), "НАЧАЛЬНЫЙ НАБОР", 18, MUTED, True)
    label(d, (1074, 458), "✓  StrongPass1 → true", 19, GREEN, mono=True)
    label(d, (1074, 511), "✓  Ab1! → false", 19, GREEN, mono=True)
    d.line((1072, 558, 1518, 558), fill=BORDER, width=1)
    label(d, (1074, 592), "Только базовые случаи.", 18, TEXT)
    label(d, (1074, 630), "Цифры показаны для", 18, MUTED)
    label(d, (1074, 660), "учебного сравнения; это", 18, MUTED)
    label(d, (1074, 690), "не результат SonarQube.", 18, YELLOW, True)
    footer(d)
    img.save(OUT / "Рисунок_2_2_Исходное_покрытие.png", quality=95)


def draw_tests():
    img, d = shell("Расширенная матрица тестов", "Ожидаемый результат")
    label(d, (52, 108), "Тестируемый компонент: PasswordStrengthChecker.IsStrong", 18, MUTED)
    rounded(d, (50, 150, 1550, 784), PANEL, BORDER, 18)
    # table header
    d.rounded_rectangle((72, 174, 1528, 226), radius=12, fill=PANEL2)
    label(d, (98, 191), "ВХОД / УСЛОВИЕ", 16, MUTED, True)
    label(d, (865, 191), "ОЖИДАНИЕ", 16, MUTED, True)
    label(d, (1130, 191), "xUNIT", 16, MUTED, True)
    label(d, (1336, 191), "NUNIT", 16, MUTED, True)
    test_rows = [
        ("StrongPass1", "strong", "true", "pass", "pass"),
        ("null", "invalid", "false", "pass", "pass"),
        ('""', "empty", "false", "pass", "pass"),
        ("Ab1!", "below minimum length", "false", "pass", "pass"),
        ("NoDigitPass!", "no digit", "false", "pass", "pass"),
        ("nouppercase1!", "no uppercase", "false", "pass", "pass"),
        ("NOLOWERCASE1!", "no lowercase", "false", "pass", "pass"),
        ("GoodPass9 / registration", "xUnit logger records true", "once", "pass", "—"),
        ("Weak1 / login", "NUnit logger records false", "once", "—", "pass"),
    ]
    y = 239
    for i, (value, condition, expected, xunit_state, nunit_state) in enumerate(test_rows):
        if i % 2 == 0:
            d.rounded_rectangle((76, y, 1524, y+51), radius=8, fill="#1B2A34")
        label(d, (98, y+12), value, 17, TEXT, mono=True)
        label(d, (510, y+12), condition, 16, MUTED)
        label(d, (885, y+12), expected, 17, TEAL, True)
        label(d, (1152, y+12), xunit_state, 16, GREEN if xunit_state == "pass" else MUTED, True)
        label(d, (1358, y+12), nunit_state, 16, GREEN if nunit_state == "pass" else MUTED, True)
        y += 58
    rounded(d, (72, 770-18, 1528, 770+20), "#223B3D", None, 12)
    label(d, (800, 771), "ПОСЛЕ РАСШИРЕНИЯ: 8 запусков xUnit + 8 запусков NUnit = 16", 17, TEAL, True, anchor="mm")
    footer(d)
    img.save(OUT / "Рисунок_2_3_Матрица_тестов.png", quality=95)


def draw_after_dashboard():
    img, d = shell("Анализ покрытия • состояние после расширения", "Демо данные")
    label(d, (52, 107), "Ожидаемое состояние после добавления граничных и mock-проверок", 18, MUTED)
    metric_card(d, 50, 148, 350, 190, "Покрытие строк", "100%", "демонстрационная модель", GREEN)
    metric_card(d, 425, 148, 350, 190, "Покрытие ветвей", "100%", "все ветви матрицы пройдены", GREEN)
    metric_card(d, 800, 148, 350, 190, "Тестовые запуски", "16", "8 xUnit + 8 NUnit", BLUE)
    metric_card(d, 1175, 148, 375, 190, "Непокрытые пути", "0", "для методов класса", GREEN)

    rounded(d, (50, 370, 940, 792), PANEL, BORDER, 18)
    label(d, (80, 397), "СОСТОЯНИЕ УЧЕБНОЙ МОДЕЛИ", 18, MUTED, True)
    checklist = [
        "✓  null и пустая строка", "✓  минимальная длина",
        "✓  наличие цифры", "✓  верхний / нижний регистр",
        "✓  запись результата в IPasswordAuditLogger",
    ]
    y = 466
    for line in checklist:
        label(d, (98, y), line, 20, GREEN)
        y += 55

    rounded(d, (970, 370, 1550, 792), PANEL, BORDER, 18)
    label(d, (1000, 397), "ПРОВЕРКА РЕЗУЛЬТАТА", 18, MUTED, True)
    # progress bars
    for y, title, pct, color in [(468, "Строки", 1.0, GREEN), (570, "Ветви", 1.0, TEAL)]:
        label(d, (1000, y), title, 18, TEXT)
        label(d, (1500, y), "100%", 18, color, True, anchor="ra")
        rounded(d, (1000, y+36, 1500, y+54), "#344652", None, 8)
        rounded(d, (1000, y+36, 1500, y+54), color, None, 8)
    label(d, (1000, 692), "Показатели сформированы как макет.", 16, YELLOW, True)
    label(d, (1000, 723), "Они не получены от реального", 16, MUTED)
    label(d, (1000, 750), "сканера SonarQube.", 16, MUTED)
    footer(d)
    img.save(OUT / "Рисунок_2_4_Итоговое_покрытие.png", quality=95)


def draw_comparison():
    img, d = shell("Сравнение показателей тестового покрытия", "Иллюстративно")
    label(d, (52, 108), "Изменение показателей в учебной модели при переходе от smoke-тестов к полной матрице", 18, MUTED)
    rounded(d, (50, 150, 1550, 792), PANEL, BORDER, 18)
    # axis and bars
    chart_x, chart_y, chart_w, chart_h = 180, 250, 850, 440
    for pct in (0, 25, 50, 75, 100):
        yy = chart_y + chart_h - int(chart_h * pct / 100)
        d.line((chart_x, yy, chart_x+chart_w, yy), fill=BORDER, width=2)
        label(d, (chart_x-32, yy), str(pct), 15, MUTED, anchor="rm")
    categories = [("Строки", 55, 100, YELLOW), ("Ветви", 50, 100, TEAL)]
    base_x = 310
    for title, before, after, color in categories:
        # bars
        for val, xx, fill, caption in [(before, base_x, YELLOW, "до"), (after, base_x+160, GREEN, "после")]:
            bh = int(chart_h * val / 100)
            d.rounded_rectangle((xx, chart_y+chart_h-bh, xx+110, chart_y+chart_h), radius=12, fill=fill)
            label(d, (xx+55, chart_y+chart_h-bh-34), f"{val}%", 19, TEXT, True, anchor="mm")
            label(d, (xx+55, chart_y+chart_h+30), caption, 16, MUTED, anchor="mm")
        label(d, (base_x+110, chart_y+chart_h+74), title, 20, TEXT, True, anchor="mm")
        base_x += 390
    # right note card
    rounded(d, (1110, 240, 1505, 690), PANEL2, BORDER, 18)
    label(d, (1140, 274), "КАК ЧИТАТЬ", 18, TEAL, True)
    notes = [
        "Покрытие показывает,", "какие строки и ветви", "выполнялись тестами.", "",
        "Это не оценка числа", "дефектов и не гарантия", "отсутствия ошибок.", "",
        "Числа на графике —", "демонстрационные."
    ]
    y = 322
    for n in notes:
        if n:
            label(d, (1140, y), n, 17, TEXT if not n.startswith("Числа") else YELLOW, n.startswith("Числа"))
        y += 33
    footer(d)
    img.save(OUT / "Рисунок_2_5_Сравнение_покрытия.png", quality=95)


if __name__ == "__main__":
    draw_project_tree_code()
    draw_before_dashboard()
    draw_tests()
    draw_after_dashboard()
    draw_comparison()
    print(f"Created illustrative figures in {OUT}")
