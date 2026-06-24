#!/usr/bin/env python3
"""
HTML 转 PPT Web 工具
浏览器打开 http://localhost:5000 使用。
"""

import os
import tempfile
import uuid
from pathlib import Path

from flask import Flask, request, send_file, render_template_string
from playwright.sync_api import sync_playwright
from pptx import Presentation
from pptx.util import Emu
from PIL import Image

app = Flask(__name__)

# 临时文件目录
UPLOAD_DIR = tempfile.mkdtemp(prefix="html2ppt_")

# ========== HTML 模板 ==========
HTML_PAGE = """
<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>HTML 转 PPT</title>
<style>
*{margin:0;padding:0;box-sizing:border-box}
body{font-family:-apple-system,"PingFang SC",sans-serif;background:#0f172a;min-height:100vh;display:flex;flex-direction:column;align-items:center;justify-content:center;color:#e2e8f0}
.container{width:600px;max-width:90vw}
h1{font-size:28px;font-weight:700;margin-bottom:8px;text-align:center;background:linear-gradient(135deg,#38bdf8,#a78bfa);-webkit-background-clip:text;-webkit-text-fill-color:transparent}
.sub{color:#64748b;text-align:center;margin-bottom:40px;font-size:14px}
.drop-zone{border:2px dashed #334155;border-radius:16px;padding:60px 40px;text-align:center;cursor:pointer;transition:all .2s;background:#1e293b}
.drop-zone:hover,.drop-zone.drag-over{border-color:#3b82f6;background:#1e3a5f}
.drop-icon{font-size:48px;margin-bottom:16px}
.drop-text{font-size:16px;color:#94a3b8;margin-bottom:8px}
.drop-hint{font-size:12px;color:#475569}
.file-input{display:none}
.file-list{margin-top:20px;width:100%}
.file-item{display:flex;align-items:center;gap:10px;padding:10px 16px;background:#1e293b;border:1px solid #334155;border-radius:8px;margin-bottom:8px;font-size:13px}
.file-item .name{flex:1;color:#cbd5e1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.file-item .size{color:#64748b;font-size:11px}
.file-item .remove{color:#ef4444;cursor:pointer;font-size:18px;padding:0 4px}
.file-item .remove:hover{color:#f87171}
.btn{display:block;width:100%;padding:14px;border:none;border-radius:10px;font-size:16px;font-weight:600;cursor:pointer;margin-top:20px;transition:all .2s}
.btn-primary{background:linear-gradient(135deg,#3b82f6,#8b5cf6);color:#fff}
.btn-primary:hover{opacity:.9;transform:translateY(-1px)}
.btn-primary:disabled{opacity:.4;cursor:not-allowed;transform:none}
.progress{margin-top:20px;display:none;text-align:center}
.progress .bar{height:4px;background:#1e293b;border-radius:2px;overflow:hidden;margin-bottom:8px}
.progress .bar-fill{height:100%;background:linear-gradient(90deg,#3b82f6,#8b5cf6);width:0;transition:width .3s}
.progress .text{font-size:13px;color:#94a3b8}
.result{margin-top:20px;text-align:center;display:none}
.result a{display:inline-flex;align-items:center;gap:8px;padding:14px 32px;background:linear-gradient(135deg,#059669,#10b981);color:#fff;border-radius:10px;font-size:16px;font-weight:600;text-decoration:none;transition:all .2s}
.result a:hover{opacity:.9;transform:translateY(-1px)}
.result .done-text{font-size:13px;color:#64748b;margin-top:8px}
.error{margin-top:16px;padding:12px;background:#7f1d1d;border:1px solid #dc2626;border-radius:8px;color:#fca5a5;font-size:13px;display:none}
</style>
</head>
<body>
<div class="container">
  <h1>HTML 转 PPT</h1>
  <p class="sub">上传 HTML 文件，自动截图生成 PowerPoint</p>

  <div class="drop-zone" id="dropZone">
    <div class="drop-icon">&#128194;</div>
    <div class="drop-text">拖入 HTML 文件到这里</div>
    <div class="drop-hint">或者点击选择文件（支持多选）</div>
    <input type="file" id="fileInput" class="file-input" accept=".html,.htm" multiple>
  </div>

  <div class="file-list" id="fileList"></div>

  <button class="btn btn-primary" id="convertBtn" disabled>转换为 PPT</button>

  <div class="progress" id="progress">
    <div class="bar"><div class="bar-fill" id="barFill"></div></div>
    <div class="text" id="progressText">准备中...</div>
  </div>

  <div class="result" id="result">
    <a id="downloadLink" href="#" download>&#128229; 下载 PPT 文件</a>
    <div class="done-text" id="doneText"></div>
  </div>

  <div class="error" id="error"></div>
</div>

<script>
const dropZone = document.getElementById('dropZone');
const fileInput = document.getElementById('fileInput');
const fileList = document.getElementById('fileList');
const convertBtn = document.getElementById('convertBtn');
const progress = document.getElementById('progress');
const barFill = document.getElementById('barFill');
const progressText = document.getElementById('progressText');
const result = document.getElementById('result');
const downloadLink = document.getElementById('downloadLink');
const doneText = document.getElementById('doneText');
const error = document.getElementById('error');

let files = [];

dropZone.addEventListener('click', () => fileInput.click());
dropZone.addEventListener('dragover', e => { e.preventDefault(); dropZone.classList.add('drag-over'); });
dropZone.addEventListener('dragleave', () => dropZone.classList.remove('drag-over'));
dropZone.addEventListener('drop', e => {
  e.preventDefault();
  dropZone.classList.remove('drag-over');
  addFiles(e.dataTransfer.files);
});
fileInput.addEventListener('change', e => addFiles(e.target.files));

function addFiles(newFiles) {
  for (const f of newFiles) {
    if (f.name.endsWith('.html') || f.name.endsWith('.htm')) {
      if (!files.find(x => x.name === f.name)) files.push(f);
    }
  }
  renderList();
}

function renderList() {
  fileList.innerHTML = files.map((f, i) =>
    '<div class="file-item">' +
      '<span class="name">' + f.name + '</span>' +
      '<span class="size">' + (f.size / 1024).toFixed(1) + ' KB</span>' +
      '<span class="remove" onclick="removeFile(' + i + ')">&times;</span>' +
    '</div>'
  ).join('');
  convertBtn.disabled = files.length === 0;
}

window.removeFile = function(i) {
  files.splice(i, 1);
  renderList();
};

convertBtn.addEventListener('click', async () => {
  if (files.length === 0) return;
  convertBtn.disabled = true;
  progress.style.display = 'block';
  result.style.display = 'none';
  error.style.display = 'none';

  const formData = new FormData();
  files.forEach(f => formData.append('files', f));

  try {
    barFill.style.width = '30%';
    progressText.textContent = '正在截图和生成 PPT...';

    const resp = await fetch('/convert', { method: 'POST', body: formData });
    if (!resp.ok) {
      const err = await resp.json();
      throw new Error(err.error || '转换失败');
    }

    barFill.style.width = '100%';
    progressText.textContent = '完成！';

    const blob = await resp.blob();
    const url = URL.createObjectURL(blob);
    downloadLink.href = url;
    const cd = resp.headers.get('Content-Disposition') || '';
    const m = cd.match(/filename="?([^";]+)"?/);
    downloadLink.download = m ? m[1] : 'output.pptx';
    doneText.textContent = '已生成 ' + files.length + ' 个 HTML 的 PPT 文件';
    result.style.display = 'block';
  } catch (e) {
    error.textContent = '错误: ' + e.message;
    error.style.display = 'block';
    progress.style.display = 'none';
  }

  convertBtn.disabled = false;
});
</script>
</body>
</html>
"""


def html_to_pptx(html_bytes: bytes, filename: str) -> bytes:
    """将 HTML 内容转为 PPTX，返回字节"""
    # 写入临时 HTML 文件
    uid = uuid.uuid4().hex[:8]
    html_path = os.path.join(UPLOAD_DIR, f"{uid}.html")
    png_path = os.path.join(UPLOAD_DIR, f"{uid}.png")
    pptx_path = os.path.join(UPLOAD_DIR, f"{uid}.pptx")

    try:
        with open(html_path, "wb") as f:
            f.write(html_bytes)

        # Playwright 截图
        url = Path(html_path).resolve().as_uri()
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            page = browser.new_page(viewport={"width": 1920, "height": 1080})
            page.goto(url, wait_until="networkidle")
            page.wait_for_timeout(500)
            page.screenshot(path=png_path, full_page=True)
            browser.close()

        # 生成 PPT
        img = Image.open(png_path)
        img_w, img_h = img.size
        img_ratio = img_w / img_h
        ppt_w, ppt_h = 13.333, 7.5
        ppt_ratio = ppt_w / ppt_h

        if img_ratio > ppt_ratio:
            pic_w = ppt_w
            pic_h = ppt_w / img_ratio
        else:
            pic_h = ppt_h
            pic_w = ppt_h * img_ratio

        left = (ppt_w - pic_w) / 2
        top = (ppt_h - pic_h) / 2

        prs = Presentation()
        prs.slide_width = Emu(int(ppt_w * 914400))
        prs.slide_height = Emu(int(ppt_h * 914400))
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        slide.shapes.add_picture(png_path, Emu(int(left * 914400)), Emu(int(top * 914400)),
                                 Emu(int(pic_w * 914400)), Emu(int(pic_h * 914400)))
        prs.save(pptx_path)

        with open(pptx_path, "rb") as f:
            return f.read()
    finally:
        for p in [html_path, png_path, pptx_path]:
            if os.path.exists(p):
                os.unlink(p)


@app.route("/")
def index():
    return render_template_string(HTML_PAGE)


@app.route("/convert", methods=["POST"])
def convert():
    files = request.files.getlist("files")
    if not files or not files[0].filename:
        return {"error": "未上传文件"}, 400

    if len(files) == 1:
        # 单文件直接返回
        f = files[0]
        pptx_bytes = html_to_pptx(f.read(), f.filename)
        out_name = Path(f.filename).stem + ".pptx"
        return pptx_bytes, 200, {
            "Content-Type": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
            "Content-Disposition": f'attachment; filename="{out_name}"'
        }
    else:
        # 多文件打包 zip
        import zipfile
        import io
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
            for f in files:
                pptx_bytes = html_to_pptx(f.read(), f.filename)
                out_name = Path(f.filename).stem + ".pptx"
                zf.writestr(out_name, pptx_bytes)
        buf.seek(0)
        return buf.read(), 200, {
            "Content-Type": "application/zip",
            "Content-Disposition": 'attachment; filename="html2ppt_output.zip"'
        }


if __name__ == "__main__":
    print("启动服务: http://localhost:5000")
    app.run(host="0.0.0.0", port=5000, debug=False)
