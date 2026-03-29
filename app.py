import base64
import io
from flask import Flask, request, send_file, jsonify
import img2pdf

app = Flask(__name__)

ALLOWED_EXTENSIONS = {'png', 'jpg', 'jpeg', 'webp', 'gif', 'bmp'}


def allowed(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


@app.route('/')
def index():
    with open('templates/index.html', encoding='utf-8') as f:
        return f.read()


@app.route('/api/export', methods=['POST'])
def export_pdf():
    data = request.get_json()
    images = data.get('images', [])

    if not images:
        return jsonify({'error': '没有图片'}), 400

    image_bytes_list = []
    for img_data in images:
        raw = img_data['data'].split(',')[1]
        image_bytes_list.append(base64.b64decode(raw))

    pdf_bytes = img2pdf.convert(*image_bytes_list)

    buf = io.BytesIO(pdf_bytes)
    buf.seek(0)

    filename = data.get('filename', 'output.pdf')
    return send_file(
        buf,
        mimetype='application/pdf',
        as_attachment=True,
        download_name=filename
    )


if __name__ == '__main__':
    app.run(debug=True, port=5000)
