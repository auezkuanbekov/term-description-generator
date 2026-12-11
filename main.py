import json
import os
import re
import time
from pathlib import Path

from openai import OpenAI
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

# =====================================
# 1. НАСТРОЙКИ
# =====================================

MODEL = "gpt-4.1-mini"

# None = обработать всю таблицу
# 3 = обработать только 3 записи
MAX_TERMS = None

DELAY_SECONDS = 0.5
SAVE_EVERY = 1

folder = Path(__file__).resolve().parent

input_file = folder / "excluded_terms.xlsx"
output_file = folder / "terms_result_all.xlsx"

client = OpenAI(
    timeout=90,
    max_retries=2
)

# =====================================
# 2. ПРОВЕРКА ДОСТУПА
# =====================================

if os.getenv("BANK_DATA_APPROVED") != "YES":
    raise SystemExit(
        "Сначала необходимо получить разрешение "
        "банка на передачу данных в OpenAI API."
    )

if not os.getenv("OPENAI_API_KEY"):
    raise SystemExit(
        "API-ключ не найден в терминале."
    )

if not input_file.exists():
    raise SystemExit(
        "Файл excluded_terms.xlsx не найден."
    )

# =====================================
# 3. ОТКРЫВАЕМ EXCEL
# =====================================

if output_file.exists():
    wb = load_workbook(output_file)
else:
    wb = load_workbook(input_file)

ws = wb.active

expected_headers = [
    "term_id",
    "name",
    "source",
    "short_desc",
    "excluded_reason"
]

actual_headers = [
    ws.cell(1, col).value
    for col in range(1, 6)
]

if actual_headers != expected_headers:
    raise SystemExit(
        "Структура Excel не соответствует ожидаемой."
    )

# =====================================
# 4. ДОБАВЛЯЕМ КОЛОНКИ
# =====================================

headers = {
    6: "Вариант 1",
    7: "Вариант 2",
    8: "Вариант 3",
    9: "Статус",
    10: "Выбранный вариант"
}

for col, title in headers.items():
    cell = ws.cell(1, col)
    cell.value = title

    cell.font = Font(
        bold=True,
        color="FFFFFF"
    )

    cell.fill = PatternFill(
        fill_type="solid",
        fgColor="24476C"
    )

    cell.alignment = Alignment(
        horizontal="center",
        vertical="center"
    )

for col in ["F", "G", "H"]:
    ws.column_dimensions[col].width = 60

ws.column_dimensions["I"].width = 24
ws.column_dimensions["J"].width = 24

ws.freeze_panes = "C2"

# =====================================
# 5. ВЫБОР ОПРЕДЕЛЕНИЯ
# =====================================

if not ws.data_validations.dataValidation:

    choice = DataValidation(
        type="list",
        formula1='"Вариант 1,Вариант 2,Вариант 3"'
    )

    choice.promptTitle = "Выбор определения"
    choice.prompt = "Выберите подходящий вариант"
    choice.showInputMessage = True

    ws.add_data_validation(choice)

    choice.add(
        f"J2:J{ws.max_row}"
    )

# =====================================
# 6. ФУНКЦИЯ ОЧИСТКИ ОПРЕДЕЛЕНИЯ
# =====================================

def clean_definition(text, term):

    text = str(text).strip()

    # Убираем нумерацию
    text = re.sub(
        r"^\s*(?:\d+[.)]\s*|[•*]\s*)",
        "",
        text
    )

    # Убираем название термина
    pattern = (
        rf"^(?:\*\*)?{re.escape(term)}"
        rf"(?:\*\*)?\s*(?:[—–:-]\s*|\s+это\s+)"
    )

    text = re.sub(
        pattern,
        "",
        text,
        flags=re.IGNORECASE
    )

    text = text.strip().strip('"«» ')

    if text:
        text = text[0].upper() + text[1:]

    return text

# =====================================
# 7. СОХРАНЕНИЕ ФАЙЛА
# =====================================

def save_result():

    temporary = folder / ".terms_temp.xlsx"

    try:
        wb.save(temporary)
        temporary.replace(output_file)

    except PermissionError:
        raise SystemExit(
            "Закрой итоговый Excel-файл "
            "и запусти скрипт повторно."
        )

# =====================================
# 8. ФОРМАТ ОТВЕТА ИИ
# =====================================

schema = {
    "type": "object",

    "properties": {
        "variant_1": {
            "type": "string"
        },
        "variant_2": {
            "type": "string"
        },
        "variant_3": {
            "type": "string"
        },
        "needs_clarification": {
            "type": "boolean"
        }
    },

    "required": [
        "variant_1",
        "variant_2",
        "variant_3",
        "needs_clarification"
    ],

    "additionalProperties": False
}

# =====================================
# 9. ГЕНЕРАЦИЯ ОПРЕДЕЛЕНИЙ
# =====================================

processed = 0
errors = 0

for row in range(2, ws.max_row + 1):

    if MAX_TERMS is not None:
        if processed >= MAX_TERMS:
            break

    # Пропускаем уже обработанные строки
    status = ws.cell(row, 9).value

    if status in [
        "Готово",
        "Требует уточнения"
    ]:
        continue

    # Исходные данные
    term = ws.cell(row, 2).value
    description = ws.cell(row, 4).value
    source = ws.cell(row, 3).value
    excluded_reason = ws.cell(row, 5).value

    if not term or not str(term).strip():
        ws.cell(row, 9, "Ошибка")
        continue

    term = str(term).strip()

    description = (
        str(description).strip()
        if description else ""
    )

    # Если описание повторяет термин
    if description.casefold() == term.casefold():
        description = ""

    if description:
        task = (
            "Создай три улучшенных определения. "
            "Сохрани смысл исходного описания."
        )
    else:
        task = (
            "Создай три определения с нуля."
        )

    processed += 1

    print(
        f"\n[{row - 1}/{ws.max_row - 1}] "
        f"Обрабатывается: {term}",
        flush=True
    )

    try:

        response = client.responses.create(

            model=MODEL,

            instructions=(
                "Ты эксперт по банковской "
                "терминологии Республики Казахстан "
                "и Data Governance. "

                "Создавай профессиональные, "
                "точные и понятные определения "
                "для банковского бизнес-глоссария. "

                "Предложи ровно три варианта "
                "одного определения. "

                "Варианты должны различаться "
                "формулировками, но сохранять "
                "одинаковый смысл. "

                "Учитывай существующее описание, "
                "если оно предоставлено. "

                "Не придумывай внутренние правила "
                "банка и неизвестные факты. "

                "Не повторяй название термина "
                "в начале определения. "

                "Не используй тире перед "
                "определением, нумерацию "
                "или списки. "

                "В каждом варианте должен быть "
                "только текст определения. "

                "Если термин неоднозначен, "
                "всё равно предложи три "
                "осторожных предварительных "
                "определения с учётом банковского "
                "контекста. "

                "В таком случае установи "
                "needs_clarification=true. "

                "Если термин однозначен, "
                "установи needs_clarification=false. "

                "Учитывай источник и причину "
                "исключения как дополнительный "
                "контекст, но не придумывай "
                "отсутствующую информацию. "

                "Если запись не является "
                "полноценным термином, "
                "создай предварительные "
                "определения и отметь "
                "необходимость уточнения. "

                "Ответ верни строго "
                "в заданном JSON-формате."
            ),

            input=(
                f"Термин: {term}\n"
                f"Исходное описание: "
                f"{description or 'Отсутствует'}\n"
                f"Источник: {source or 'Не указан'}\n"
                f"Причина исключения: "
                f"{excluded_reason or 'Не указана'}\n"
                f"Задача: {task}"
            ),

            text={
                "format": {
                    "type": "json_schema",
                    "name": "term_definitions",
                    "strict": True,
                    "schema": schema
                }
            },

            store=False
        )

        # Читаем ответ ИИ
        result = json.loads(
            response.output_text
        )

        variants = [
            clean_definition(
                result[f"variant_{i}"],
                term
            )
            for i in range(1, 4)
        ]

        # Проверяем результат
        if not all(variants):
            raise ValueError(
                "ИИ вернул пустое определение"
            )

        if len(set(
            v.casefold() for v in variants
        )) != 3:
            raise ValueError(
                "ИИ вернул одинаковые определения"
            )

        # Записываем три определения
        for col, variant in enumerate(
            variants, start=6
        ):
            cell = ws.cell(row, col)
            cell.value = variant

            cell.alignment = Alignment(
                wrap_text=True,
                vertical="top"
            )

        # Определяем статус
        if result["needs_clarification"]:
            ws.cell(
                row, 9, "Требует уточнения"
            )
        else:
            ws.cell(row, 9, "Готово")

        print(
            f"Статус: {ws.cell(row, 9).value}"
        )

    except Exception as error:

        errors += 1

        ws.cell(row, 9, "Ошибка")

        print(
            f"Ошибка: {error}"
        )

    # Сохраняем прогресс
    if processed % SAVE_EVERY == 0:
        save_result()

    time.sleep(DELAY_SECONDS)

# =====================================
# 10. ЗАВЕРШЕНИЕ
# =====================================

save_result()

print("\nОбработка завершена!")
print(f"Обработано: {processed}")
print(f"Ошибок: {errors}")
print(f"Результат: {output_file}")