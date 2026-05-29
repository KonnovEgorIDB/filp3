# 📄 Генератор деловых писем (DOCX)

Веб-приложение на **Python + Flask** для автоматической генерации деловых писем в формате `.docx` по шаблону с плейсхолдерами.

---

## 🏗️ Структура проекта

```
letter-generator/
├── app.py                 # Flask-приложение (веб-сервер, маршруты)
├── letter_generator.py    # Логика замены плейсхолдеров и генерации приложений
├── create_template.py     # Скрипт создания шаблона template.docx
├── template.docx          # Шаблон письма с плейсхолдерами (создаётся автоматически)
├── requirements.txt       # Зависимости Python
├── generated/             # Временные сгенерированные файлы (создаётся автоматически)
└── templates/
    └── index.html         # Веб-форма ввода данных
```

---

## 📋 Плейсхолдеры шаблона

| Плейсхолдер | Описание |
|---|---|
| `{SENDER_ORG}` | Полное название организации-отправителя |
| `{SENDER_SHORT}` | Краткое название |
| `{SENDER_PHONE}` | Телефон |
| `{SENDER_FAX}` | Факс |
| `{SENDER_EMAIL}` | E-mail |
| `{SENDER_OKPO}` | ОКПО |
| `{SENDER_OGRN}` | ОГРН |
| `{SENDER_INN}` | ИНН |
| `{SENDER_KPP}` | КПП |
| `{DATE}` | Дата письма |
| `{DOC_NUMBER}` | Исходящий номер |
| `{REPLY_TO_NUMBER}` | Номер входящего письма |
| `{REPLY_TO_DATE}` | Дата входящего письма |
| `{RECIPIENT_POST}` | Должность адресата |
| `{RECIPIENT_ORG}` | Организация адресата |
| `{RECIPIENT_NAME}` | ФИО адресата (дат. падеж) |
| `{LETTER_SUBJECT}` | Тема письма |
| `{LETTER_GREETING}` | Приветствие |
| `{LETTER_BODY}` | Основной текст письма |
| `{APPENDIX_LIST}` | Список приложений (заполняется автоматически) |
| `{SIGNER_POST}` | Должность подписанта |
| `{SIGNER_NAME}` | ФИО подписанта |
| `{CONTACT_NAME}` | Контактное лицо |
| `{CONTACT_PHONE}` | Телефон контактного лица |

---

## 🚀 Запуск проекта

### 1. Клонировать репозиторий

```bash
git clone https://github.com/ВАШ_ЛОГИН/letter-generator.git
cd letter-generator
```

### 2. Создать виртуальное окружение и установить зависимости

```bash
# Windows
python -m venv venv
venv\Scripts\activate

# macOS / Linux
python3 -m venv venv
source venv/bin/activate
```

```bash
pip install -r requirements.txt
```

### 3. Создать шаблон DOCX

```bash
python create_template.py
```

После этого появится файл `template.docx` — шаблон письма с плейсхолдерами.  
Его можно открыть в Word и увидеть маркеры типа `{SENDER_ORG}`, `{LETTER_BODY}` и т.д.

### 4. Запустить сервер

```bash
python app.py
```

В терминале появится:
```
🚀 Сервер запущен: http://127.0.0.1:5000
```

### 5. Открыть в браузере

Перейдите по адресу: **http://127.0.0.1:5000**

---

## ✅ Как пользоваться

1. Заполните поля формы (обязательные отмечены `*`)
2. При необходимости нажмите **«+ Добавить приложение»** для каждого приложения к письму
3. Нажмите **«Сгенерировать DOCX»**
4. Документ скачается автоматически
5. Откройте в Microsoft Word или LibreOffice Writer для проверки

---

## 📎 Функциональность приложений к письму

- **Одно приложение** → в тексте: `Приложение:` (без номера), в конце документа — метка `Приложение` справа
- **Несколько приложений** → в тексте: нумерованный список `1. ... на N л.`, в конце документа — метки `Приложение 1`, `Приложение 2` и т.д.
- Количество страниц приложения рассчитывается автоматически (~2000 символов = 1 стр.)
- Каждое приложение начинается с новой страницы

---

## 🔧 Технологии

| Компонент | Технология |
|---|---|
| Язык | Python 3.10+ |
| Веб-фреймворк | Flask 3.x |
| Работа с DOCX | python-docx |
| Фронтенд | HTML5 / Vanilla JS / CSS3 |
| Шаблонизатор | Jinja2 (встроен в Flask) |

---

## 📁 Как опубликовать на GitHub

```bash
git init
git add .
git commit -m "feat: letter generator with DOCX template and appendices"
git branch -M main
git remote add origin https://github.com/ВАШ_ЛОГИН/letter-generator.git
git push -u origin main
```

---

## 🛠️ Возможные проблемы

| Проблема | Решение |
|---|---|
| `ModuleNotFoundError: flask` | Выполните `pip install -r requirements.txt` |
| `template.docx не найден` | Выполните `python create_template.py` |
| Порт 5000 занят | Измените порт: `app.run(port=8080)` в `app.py` |
| На macOS порт 5000 занят AirPlay | Используйте порт 8080 или 8000 |
