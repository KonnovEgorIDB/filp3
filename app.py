"""
app.py — Flask-приложение для генерации деловых писем в формате DOCX.
Поддерживает живой предпросмотр через конвертацию в PDF (LibreOffice).
"""

import os
import uuid
import glob
import time
import subprocess
import tempfile
from flask import Flask, render_template, request, send_file, jsonify, abort
from letter_generator import generate_letter, build_replacements

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024

BASE_DIR     = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_PATH = os.path.join(BASE_DIR, 'template.docx')
OUTPUT_DIR   = os.path.join(BASE_DIR, 'generated')
os.makedirs(OUTPUT_DIR, exist_ok=True)

# Обязательные поля и их метки
REQUIRED_FIELDS = {
    'sender_org':     'Организация отправителя',
    'recipient_post': 'Должность адресата',
    'recipient_name': 'ФИО адресата',
    'letter_subject': 'Тема письма',
    'letter_body':    'Текст письма',
    'signer_post':    'Должность подписанта',
    'signer_name':    'ФИО подписанта',
}


# ─────────────────────────────────────────────
#  Утилиты
# ─────────────────────────────────────────────

def cleanup_old_files():
    """Удалить файлы старше 1 часа."""
    now = time.time()
    for f in glob.glob(os.path.join(OUTPUT_DIR, '*')):
        if os.path.getmtime(f) < now - 3600:
            try:
                os.remove(f)
            except OSError:
                pass


def docx_to_pdf(docx_path: str, out_dir: str) -> str | None:
    """
    Конвертировать DOCX в PDF через LibreOffice.
    Возвращает путь к PDF или None при ошибке.
    """
    try:
        result = subprocess.run(
            ['soffice', '--headless', '--convert-to', 'pdf',
             docx_path, '--outdir', out_dir],
            capture_output=True, text=True, timeout=30
        )
        if result.returncode != 0:
            print(f'LibreOffice error: {result.stderr}')
            return None
        # LibreOffice сохраняет файл с тем же именем но .pdf
        base = os.path.splitext(os.path.basename(docx_path))[0]
        pdf_path = os.path.join(out_dir, base + '.pdf')
        return pdf_path if os.path.exists(pdf_path) else None
    except Exception as e:
        print(f'PDF conversion error: {e}')
        return None


def build_letter_from_request(form: dict):
    """Общая логика: данные формы → replacements + appendices."""
    replacements = build_replacements(form)
    appendices = [
        a for a in form.get('appendices', [])
        if a.get('title', '').strip() or a.get('body', '').strip()
    ]
    return replacements, appendices


# ─────────────────────────────────────────────
#  Маршруты
# ─────────────────────────────────────────────

@app.route('/')
def index():
    return render_template('index.html')


@app.route('/preview', methods=['POST'])
def preview():
    """
    Сгенерировать DOCX по текущим данным формы,
    конвертировать в PDF и вернуть его для отображения в iframe.
    """
    try:
        form = request.get_json(force=True)
    except Exception:
        return jsonify({'error': 'Bad JSON'}), 400

    if not os.path.exists(TEMPLATE_PATH):
        return jsonify({'error': 'Шаблон не найден'}), 500

    replacements, appendices = build_letter_from_request(form)

    # Генерируем во временную папку
    uid = uuid.uuid4().hex[:8]
    tmp_docx = os.path.join(OUTPUT_DIR, f'preview_{uid}.docx')

    try:
        generate_letter(TEMPLATE_PATH, tmp_docx, replacements, appendices)
        pdf_path = docx_to_pdf(tmp_docx, OUTPUT_DIR)

        if not pdf_path:
            return jsonify({'error': 'Ошибка конвертации в PDF'}), 500

        pdf_name = os.path.basename(pdf_path)
        return jsonify({'pdf': f'/preview-file/{pdf_name}', 'success': True})

    except Exception as e:
        return jsonify({'error': str(e)}), 500
    finally:
        # Удаляем промежуточный DOCX (PDF оставляем для отдачи)
        try:
            os.remove(tmp_docx)
        except OSError:
            pass


@app.route('/preview-file/<filename>')
def preview_file(filename):
    """Отдать PDF-файл предпросмотра для iframe."""
    safe = os.path.basename(filename)
    if not safe.endswith('.pdf'):
        abort(404)
    path = os.path.join(OUTPUT_DIR, safe)
    if not os.path.exists(path):
        abort(404)
    return send_file(path, mimetype='application/pdf')


@app.route('/generate', methods=['POST'])
def generate():
    """Сгенерировать финальный DOCX и отдать на скачивание."""
    cleanup_old_files()

    try:
        form = request.get_json(force=True)
    except Exception:
        return jsonify({'error': 'Неверный формат данных'}), 400

    # Валидация
    missing = [v for k, v in REQUIRED_FIELDS.items()
               if not form.get(k, '').strip()]
    if missing:
        return jsonify({
            'error': 'Не заполнены обязательные поля: ' + ', '.join(missing)
        }), 400

    if not os.path.exists(TEMPLATE_PATH):
        return jsonify({'error': 'Шаблон template.docx не найден'}), 500

    replacements, appendices = build_letter_from_request(form)

    filename = f'letter_{uuid.uuid4().hex[:8]}.docx'
    output_path = os.path.join(OUTPUT_DIR, filename)

    try:
        generate_letter(TEMPLATE_PATH, output_path, replacements, appendices)
    except Exception as e:
        return jsonify({'error': f'Ошибка генерации: {str(e)}'}), 500

    return jsonify({'filename': filename, 'success': True})


@app.route('/download/<filename>')
def download(filename):
    """Скачать финальный DOCX."""
    safe = os.path.basename(filename)
    if not safe.endswith('.docx') or not safe.startswith('letter_'):
        abort(404)
    path = os.path.join(OUTPUT_DIR, safe)
    if not os.path.exists(path):
        abort(404)
    return send_file(
        path,
        as_attachment=True,
        download_name='Письмо.docx',
        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    )


if __name__ == '__main__':
    if not os.path.exists(TEMPLATE_PATH):
        print('⚠️  Шаблон не найден. Создаю template.docx...')
        import create_template
        create_template.create_template()

    port = int(os.environ.get('PORT', 8080))
    print(f'🚀 Сервер запущен: http://127.0.0.1:{port}')
    app.run(debug=True, host='0.0.0.0', port=port)
