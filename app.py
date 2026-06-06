from flask import Flask, request, send_file
from pptx import Presentation
from io import BytesIO

app = Flask(__name__)

def replace_placeholders_in_shape(shape, data):
    if not shape.has_text_frame:
        return
    text = shape.text
    if not text:
        return
    new_text = text
    for key, value in data.items():
        new_text = new_text.replace(f"{{{{{key}}}}}", str(value))
    if new_text != text:
        shape.text = new_text

def fill_template(template_path, data):
    prs = Presentation(template_path)
    for slide in prs.slides:
        for shape in slide.shapes:
            replace_placeholders_in_shape(shape, data)
        for shape in slide.shapes:
            if shape.has_table:
                table = shape.table
                for row in table.rows:
                    for cell in row.cells:
                        replace_placeholders_in_shape(cell, data)
    stream = BytesIO()
    prs.save(stream)
    stream.seek(0)
    return stream

@app.route('/generate', methods=['POST'])
def generate_ppt():
    try:
        data = request.get_json()
        if not data:
            return {"error": "missing JSON body"}, 400
        ppt_stream = fill_template("template.pptx", data)
        return send_file(
            ppt_stream,
            as_attachment=True,
            download_name="final_plan.pptx",
            mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation"
        )
    except Exception as e:
        return {"error": str(e)}, 500

@app.route('/health', methods=['GET'])
def health():
    return {"status": "ok"}

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=8080)