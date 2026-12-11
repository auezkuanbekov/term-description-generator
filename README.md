# Term Description Generator

**Artificial Intelligence · Data Governance · Banking · Process Automation**

[English](#english) | [Русский](#русский)

---

## English

### Project Overview

An AI-powered tool for generating and improving banking terminology definitions using the OpenAI API.

The goal is to automate the preparation of business glossary definitions, reduce manual work, and improve terminology consistency.

### Key Features

- Generation of three definition variants for each term
- Improvement of existing definitions
- Generation of new definitions from scratch
- Consideration of banking context and source information
- Identification of terms requiring clarification
- Automatic Excel file processing and formatting
- Validation and cleaning of generated definitions
- Manual selection of the preferred definition
- Automatic progress saving and processing resumption
- Error handling and status tracking

### Project Workflow

1. Load terminology data from an Excel file.
2. Analyze existing descriptions and additional context.
3. Generate three definition variants using AI.
4. Validate and clean the generated definitions.
5. Identify terms requiring clarification.
6. Save the results to an Excel file.
7. Select the preferred definition for expert review.

### Technology Stack

| Technology | Purpose |
|---|---|
| Python | Processing logic and automation |
| OpenAI API | AI-powered definition generation |
| GPT-4.1 mini | Language model |
| OpenPyXL | Excel processing and formatting |
| JSON Schema | Structured AI responses |
| Git, GitHub | Version control |

### Repository Structure

| File | Description |
|---|---|
| `main.py` | Main processing and automation logic |
| `test_ai.py` | OpenAI API connection test |
| `requirements.txt` | Project dependencies |
| `.gitignore` | Git exclusion rules |

### Input and Output

| File | Description |
|---|---|
| `excluded_terms.xlsx` | Input terminology data |
| `terms_result_all.xlsx` | Generated definitions and processing results |

Excel data files are not included in the repository.

### Business Value

The project demonstrates how artificial intelligence can support Data Governance and business glossary management.

The solution helps reduce manual work, standardize terminology, accelerate definition preparation, and simplify expert review.

### Data Security and Validation

The script requires an OpenAI API key and confirmation of data processing approval before execution.

AI-generated definitions require expert review before final approval.

---

## Русский

### Описание проекта

Инструмент на основе искусственного интеллекта для генерации и улучшения определений банковских терминов с использованием OpenAI API.

Цель — автоматизировать подготовку определений для бизнес-глоссария, сократить объём ручной работы и обеспечить единообразие терминологии.

### Основной функционал

- Генерация трёх вариантов определения каждого термина
- Улучшение существующих определений
- Создание новых определений с нуля
- Учёт банковского контекста и информации об источнике
- Выявление терминов, требующих уточнения
- Автоматическая обработка и форматирование Excel-файлов
- Проверка и очистка сгенерированных определений
- Ручной выбор подходящего определения
- Автоматическое сохранение прогресса и продолжение обработки
- Обработка ошибок и отслеживание статусов

### Этапы проекта

1. Загрузка терминов из Excel-файла.
2. Анализ существующих описаний и дополнительного контекста.
3. Генерация трёх вариантов определения с помощью ИИ.
4. Проверка и очистка сгенерированных определений.
5. Выявление терминов, требующих уточнения.
6. Сохранение результатов в Excel-файл.
7. Выбор подходящего определения для экспертной проверки.

### Стек технологий

| Технология | Назначение |
|---|---|
| Python | Логика обработки и автоматизация |
| OpenAI API | Генерация определений с помощью ИИ |
| GPT-4.1 mini | Языковая модель |
| OpenPyXL | Обработка и форматирование Excel |
| JSON Schema | Структурированные ответы ИИ |
| Git, GitHub | Контроль версий |

### Структура репозитория

| Файл | Описание |
|---|---|
| `main.py` | Основная логика обработки и автоматизации |
| `test_ai.py` | Проверка подключения к OpenAI API |
| `requirements.txt` | Зависимости проекта |
| `.gitignore` | Правила исключения файлов Git |

### Входные и выходные данные

| Файл | Описание |
|---|---|
| `excluded_terms.xlsx` | Исходные данные о терминах |
| `terms_result_all.xlsx` | Сгенерированные определения и результаты обработки |

Excel-файлы с данными не включены в репозиторий.

### Бизнес-ценность

Проект демонстрирует применение искусственного интеллекта в Data Governance и управлении бизнес-глоссарием.

Решение позволяет сократить объём ручной работы, стандартизировать терминологию, ускорить подготовку определений и упростить экспертную проверку.

### Безопасность данных и проверка результатов

Для запуска скрипта необходим API-ключ OpenAI и подтверждение наличия разрешения на обработку данных.

Сгенерированные ИИ определения подлежат экспертной проверке перед окончательным утверждением.
