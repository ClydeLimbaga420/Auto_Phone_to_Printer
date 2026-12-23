from flask import Flask, request, render_template_string, redirect, url_for, flash, send_from_directory, jsonify
from werkzeug.exceptions import BadRequest, RequestEntityTooLarge
from werkzeug.utils import secure_filename
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Emu, Inches
from PIL import Image as PILImage, ImageOps
import json, os, subprocess, socket, threading, time, uuid
from pathlib import Path

APP_DIR = Path(__file__).resolve().parent
UPLOAD_DIR = APP_DIR / "print_queue"
UPLOAD_DIR.mkdir(exist_ok=True)
PREVIEW_DIR = APP_DIR / "preview_cache"
PREVIEW_DIR.mkdir(exist_ok=True)
PREVIEW_TTL_SECONDS = 3600

# SumatraPDF handles these well (including paper size/copies settings).
SUMATRA_EXTS = {"pdf", "xps", "djvu", "cbz", "cbr", "epub", "mobi", "chm"}
# Other common formats are printed via the Windows default app for that file type.
OTHER_EXTS = {
    "doc", "docx", "rtf", "odt", "txt", "csv",
    "xls", "xlsx", "ods",
    "ppt", "pptx", "odp",
    "jpg", "jpeg", "png", "bmp", "gif", "tif", "tiff", "webp",
}
ALLOWED = SUMATRA_EXTS | OTHER_EXTS

SUMATRA = Path(r"C:\Users\admin\AppData\Local\SumatraPDF\SumatraPDF.exe")  # Optional: put portable SumatraPDF.exe here
PRINTER_NAME = "EPSON L6490 Series"  # Leave blank to use Windows default printer
DELETE_AFTER_SECONDS = 60  # Remove queued files shortly after the print job is sent
DELETE_RETRIES = 5         # Useful if a file is still open in Word
DELETE_RETRY_SECONDS = 30
app = Flask(__name__)
app.secret_key = "change-this-local-shop-key"
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024  # 100 MB per upload

ACCEPT = ",".join("." + ext for ext in sorted(ALLOWED))

PAGE = """
<!doctype html><html><head><meta name="viewport" content="width=device-width, initial-scale=1">
<title>iPRINT iCARE - Print Upload</title>
<style>
body{font-family:Arial,sans-serif;background:#f4f6f8;margin:0;padding:20px;color:#222}
main{max-width:560px;margin:20px auto;background:white;padding:24px;border-radius:14px;box-shadow:0 3px 14px #0001}
.brand{display:flex;align-items:center;gap:12px;margin-bottom:18px}
.brand img{width:48px;height:48px;object-fit:contain;border-radius:8px;flex:0 0 auto}
.brand h1{color:#1769aa;font-size:28px;margin:0;line-height:1.1}
.brand p{margin:4px 0 0;color:#555;font-size:14px}
label{display:block;margin:16px 0 7px;font-weight:bold}
input,select,button{width:100%;box-sizing:border-box;padding:12px;border:1px solid #ccc;border-radius:8px;font-size:16px}
button{background:#1769aa;color:white;border:0;margin-top:20px;font-weight:bold;cursor:pointer}
button:hover{background:#145d96}
.note{font-size:13px;color:#555}.msg{background:#e5f6e8;padding:10px;border-radius:8px}
details{margin-top:16px;border:1px solid #e3e7eb;border-radius:10px;padding:10px 12px;background:#fafbfc}
summary{cursor:pointer;font-weight:bold;color:#1769aa}
.grid{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-top:10px}
.grid .full{grid-column:1 / -1}
.grid label{margin:0 0 5px;font-size:14px}
.grid input,.grid select{padding:10px;font-size:14px}
.checkrow{display:flex;align-items:flex-start;gap:10px;margin-top:16px;background:#f0f7fc;border:1px solid #cfe3f3;border-radius:10px;padding:12px}
.checkrow input{width:20px;height:20px;margin:2px 0 0;flex:0 0 auto;padding:0}
.checkrow label{margin:0;font-weight:bold;font-size:15px}
.checkrow .hint{display:block;font-weight:normal;color:#555;font-size:13px;margin-top:3px}
.pending{margin:18px 0;padding:14px;border:2px solid #f0b429;background:#fffaf0;border-radius:12px}
.pending h2{font-size:18px;color:#8a3b00;margin:0 0 6px}
.pending-row{display:flex;align-items:center;gap:8px;flex-wrap:wrap;padding:10px 0;border-top:1px solid #f3d9a8}
.pending-row:first-of-type{border-top:0}
.pending-info{flex:1 1 190px;min-width:0}
.pending-info strong{display:block;overflow-wrap:anywhere}
.pending-row form{flex:0 0 auto;margin:0}
.pending-row button.small{width:auto;margin:0;padding:8px 10px;font-size:13px}
.pending-row button.gray{background:#6b7280}
.pending-row button.red{background:#b91c1c}
[hidden]{display:none!important}
.preview{margin-top:14px;border:1px solid #d7e3ee;border-radius:10px;padding:12px;background:#fafbfc;display:none}
.preview.show{display:block}
.preview-title{font-weight:bold;color:#1769aa;margin-bottom:8px}
.preview-stage{height:280px;display:flex;align-items:center;justify-content:center;overflow:auto;background:#fff;border:1px dashed #cbd5e1;border-radius:8px;padding:8px}
.preview-stage img{max-width:100%;max-height:100%;object-fit:contain;transform-origin:center;transition:transform .15s}
.preview-stage iframe{width:100%;height:100%;border:0}
.preview-controls{display:grid;grid-template-columns:1fr auto;gap:10px;margin-top:10px;align-items:end}
.preview-controls input[type=range]{padding:0}
.preview-buttons{display:flex;gap:8px}
.preview-buttons button{width:auto;margin:0;padding:8px 10px;font-size:14px}
.selected-title{font-weight:bold;color:#1769aa;margin-bottom:8px;font-size:14px}
.selected-title .note{font-weight:normal;font-size:12px}
.file-list{display:flex;flex-direction:column;gap:8px;margin-bottom:10px}
.file-row{display:flex;align-items:center;gap:6px;background:#fff;border:1px solid #d7e3ee;border-radius:8px}
.file-row.active{background:#eaf4fb;border-color:#1769aa;box-shadow:inset 0 0 0 1px #1769aa}
.file-open{flex:1 1 auto;width:auto;margin:0;padding:8px 10px;border:0;background:transparent;color:#222;font-size:14px;text-align:left;display:flex;align-items:center;gap:10px;border-radius:8px}
.file-remove{flex:0 0 auto;width:38px;height:38px;margin:0 8px 0 0;padding:0;border:1px solid #f3c2c2;border-radius:8px;background:#fff1f1;color:#b91c1c;line-height:1}
.file-remove:hover{background:#ffe0e0}
.trash-icon{width:16px;height:16px;fill:none;stroke:currentColor;stroke-width:2;stroke-linecap:round;stroke-linejoin:round;vertical-align:-3px}
.file-remove .trash-icon{width:18px;height:18px;vertical-align:middle}
.pending-row button .trash-icon{width:14px;height:14px;margin-right:4px}
.file-index{flex:0 0 26px;height:26px;border-radius:50%;background:#1769aa;color:#fff;display:flex;align-items:center;justify-content:center;font-size:13px;font-weight:bold}
.file-thumb{flex:0 0 38px;width:38px;height:38px;object-fit:cover;border-radius:6px;background:#f1f5f9;border:1px solid #e2e8f0}
.file-icon{display:flex;align-items:center;justify-content:center;font-size:11px;font-weight:bold;color:#1769aa}
.file-detail{flex:1 1 auto;min-width:0}
.file-name{display:block;font-weight:bold;overflow-wrap:anywhere}
.file-meta{display:block;font-size:12px;color:#666;margin-top:2px}
.file-view{display:none;flex:0 0 auto;font-size:11px;font-weight:bold;color:#1769aa}
.file-row.active .file-view{display:block}
.preview-status{font-size:13px;color:#555;margin-top:8px}
@media (max-width:520px){.grid{grid-template-columns:1fr}.preview-controls{grid-template-columns:1fr}}
</style></head><body><main>
<div class="brand">
  {% if logo_url %}<img src="{{ logo_url }}" alt="iPRINT iCARE logo">{% endif %}
  <div>
    <h1>iPRINT iCARE</h1>
    <p>Upload your document for printing.</p>
  </div>
</div>
{% with messages = get_flashed_messages() %}{% if messages %}{% for m in messages %}<p class="msg">{{m}}</p>{% endfor %}{% endif %}{% endwith %}

{% if pending %}
<section class="pending">
  <h2>Files waiting after editing</h2>
  <p class="note" style="margin:0 0 8px">Open in Word, edit, save, then press Print. These files are not printed until you confirm. Printed files are deleted automatically shortly after printing.</p>
  {% for item in pending %}
  <div class="pending-row">
    <div class="pending-info">
      <strong>{{ item.meta.original_name }}</strong>
      <span class="note">{{ item.meta.paper }} &bull; {{ item.meta.copies }} copy/copies{% if item.meta.print_type == 'word_image' %} &bull; image in Word doc{% endif %}</span>
    </div>
    <form method="post" action="{{ url_for('pending_open', token=item.token) }}"><button class="small gray" type="submit">Open again</button></form>
    <form method="post" action="{{ url_for('pending_print', token=item.token) }}"><button class="small print-btn" type="submit">Print</button></form>
    <form method="post" action="{{ url_for('pending_delete', token=item.token) }}" onsubmit="return confirm('Delete this pending file?')"><button class="small red" type="submit"><svg class="trash-icon" viewBox="0 0 24 24" aria-hidden="true"><path d="M3 6h18"></path><path d="M8 6V4h8v2"></path><path d="M19 6l-1 14H6L5 6"></path><path d="M10 11v6"></path><path d="M14 11v6"></path></svg> Delete</button></form>
  </div>
  {% endfor %}
</section>
{% endif %}

<form method="post" enctype="multipart/form-data">
<label>Document files (select one or more)</label><input type="file" name="files" id="fileInput" accept="{{ accept }}" multiple required>

<div id="previewBox" class="preview">
  <div class="preview-title">Preview &amp; adjust</div>
  <div id="selectionBox" hidden>
    <div class="selected-title">Selected files (<span id="fileCount">0</span>) <span class="note">— tap a file to preview and adjust it</span></div>
    <div id="fileList" class="file-list"></div>
  </div>
  <div id="previewStage" class="preview-stage">
    <img id="previewImage" src="" alt="Image preview" hidden>
    <iframe id="previewFrame" title="PDF preview" hidden></iframe>
  </div>
  <div id="imageControls" class="preview-controls" hidden>
    <div>
      <label for="image_scale">Print size: <span id="scaleValue">100%</span> <span class="note">(100% = fit to page)</span></label>
      <input type="range" id="image_scale" name="image_scale" min="25" max="100" step="5" value="100">
    </div>
    <div class="preview-buttons">
      <button type="button" id="rotateLeft">&#8630; Rotate</button>
      <button type="button" id="rotateRight">Rotate &#8631;</button>
      <input type="hidden" id="image_rotation" name="image_rotation" value="0">
    </div>
  </div>
  <a id="previewOpen" href="#" target="_blank" rel="noopener" hidden style="display:inline-block;margin-top:8px">Open preview in new tab</a>
  <div id="previewStatus" class="preview-status" hidden></div>
  <div id="fileSettings"></div>
</div>

<label for="copies">Number of copies</label><input type="number" id="copies" name="copies" min="1" max="999" step="1" value="1" inputmode="numeric" required>
<label>Paper size</label><select name="paper"><option value="A4">A4</option><option value="Letter">Letter</option><option value="Legal">Legal</option></select>

<div class="checkrow">
  <input type="checkbox" id="edit_word" name="edit_word" value="1">
  <label for="edit_word">Open in Word on this PC before printing
    <span class="hint">Edit and save on the desktop, then press Print above. Images are placed into a Word document automatically.</span>
  </label>
</div>

<details>
  <summary>Editing options (optional)</summary>
  <div class="grid">
    <div class="full">
      <label>Image size in Word (for image uploads)</label>
      <select name="image_word_size">
        <option value="fit">Fit to page (recommended)</option>
        <option value="wide">Wide (90% of page width)</option>
        <option value="half">Half page width</option>
      </select>
    </div>
  </div>
  <p class="note" style="margin:10px 0 0">These options apply only when "Open in Word" is selected. You can still resize/crop manually in Word.</p>
</details>

<details>
  <summary>More print options (optional)</summary>
  <div class="grid">
    <div>
      <label>Pages</label>
      <select name="page_subset">
        <option value="">All pages</option>
        <option value="odd">Odd pages only</option>
        <option value="even">Even pages only</option>
      </select>
    </div>
    <div>
      <label>Color</label>
      <select name="color_mode">
        <option value="">Printer default</option>
        <option value="color">Color</option>
        <option value="monochrome">Grayscale / Black &amp; white</option>
      </select>
    </div>
    <div>
      <label>Sides</label>
      <select name="duplex">
        <option value="">Printer default</option>
        <option value="simplex">One-sided</option>
        <option value="duplexlong">Two-sided (long edge)</option>
        <option value="duplexshort">Two-sided (short edge)</option>
      </select>
    </div>
    <div>
      <label>Orientation</label>
      <select name="orientation">
        <option value="">Printer default</option>
        <option value="portrait">Portrait</option>
        <option value="landscape">Landscape</option>
      </select>
    </div>
    <div>
      <label>Paper type</label>
      <select name="paper_type">
        <option value="">Printer default</option>
        <option value="plain">Plain paper</option>
        <option value="glossy">Glossy / Photo glossy</option>
        <option value="matte">Matte</option>
        <option value="photo">Photo paper</option>
      </select>
    </div>
    <div class="full">
      <label>Page range (optional)</label>
      <input type="text" name="page_range" placeholder="e.g. 1-5,8 (leave blank for all)">
    </div>
  </div>
  <p class="note" style="margin:10px 0 0">Advanced options are applied when supported (best for PDF). Some options may be ignored for Word/images depending on the printer or app.</p>
</details>

<p class="note">Supported: PDF, Word (DOC/DOCX), Excel, PowerPoint, images, text, and more. Printed files are deleted automatically shortly after printing. Check with the shop attendant before submitting multiple or color copies.</p>
<button type="submit" id="submit-btn">Send to print queue</button>
</form>
<script>
(function () {
  var wordBox = document.getElementById('edit_word');
  var submitBtn = document.getElementById('submit-btn');
  var printBtns = document.querySelectorAll('.pending-row button.print-btn');
  function updateMode() {
    var wordMode = !!(wordBox && wordBox.checked);
    if (submitBtn) {
      submitBtn.textContent = wordMode ? 'Send to Word editing' : 'Send to print queue';
    }
    for (var i = 0; i < printBtns.length; i++) {
      printBtns[i].style.display = wordMode ? 'none' : '';
    }
  }
  if (wordBox) { wordBox.addEventListener('change', updateMode); }
  updateMode();

  var fileInput = document.getElementById('fileInput');
  var previewBox = document.getElementById('previewBox');
  var selectionBox = document.getElementById('selectionBox');
  var fileCount = document.getElementById('fileCount');
  var fileList = document.getElementById('fileList');
  var fileSettings = document.getElementById('fileSettings');
  var previewImage = document.getElementById('previewImage');
  var previewFrame = document.getElementById('previewFrame');
  var previewOpen = document.getElementById('previewOpen');
  var previewStatus = document.getElementById('previewStatus');
  var imageControls = document.getElementById('imageControls');
  var scaleRange = document.getElementById('image_scale');
  var scaleValue = document.getElementById('scaleValue');
  var rotationInput = document.getElementById('image_rotation');
  var rotateLeft = document.getElementById('rotateLeft');
  var rotateRight = document.getElementById('rotateRight');

  var states = [];
  var selectedIndex = 0;
  var buttons = [];
  var rows = [];
  var settingInputs = [];
  var trashSvg = '<svg class="trash-icon" viewBox="0 0 24 24" aria-hidden="true">' +
    '<path d="M3 6h18"></path>' +
    '<path d="M8 6V4h8v2"></path>' +
    '<path d="M19 6l-1 14H6L5 6"></path>' +
    '<path d="M10 11v6"></path>' +
    '<path d="M14 11v6"></path>' +
    '</svg>';

  function stabilizeState(state) {
    if (state.readyPromise) { return state.readyPromise; }
    var original = state.file;
    state.readyPromise = new Promise(function (resolve) {
      var done = function () { resolve(); };
      try {
        var reader = new FileReader();
        reader.onload = function () {
          try {
            // Copy the selected file into memory right away. Some Android pickers
            // invalidate the original file URI later, causing ERR_UPLOAD_FILE_CHANGED.
            var copy = new File([reader.result], original.name, {
              type: original.type || 'application/octet-stream',
              lastModified: original.lastModified || Date.now()
            });
            state.file = copy;
          } catch (err) {}
          done();
        };
        reader.onerror = done;
        reader.readAsArrayBuffer(original);
      } catch (err) {
        done();
      }
    });
    return state.readyPromise;
  }

  function syncFileInput() {
    if (!fileInput || typeof DataTransfer === 'undefined') { return; }
    try {
      var dt = new DataTransfer();
      for (var i = 0; i < states.length; i++) {
        dt.items.add(states[i].file);
      }
      fileInput.files = dt.files;
    } catch (err) {}
  }

  function isImage(file) { return file.type.indexOf('image/') === 0; }
  function isPdf(file) { return file.type === 'application/pdf' || /\\.pdf$/i.test(file.name); }

  function formatBytes(bytes) {
    if (bytes === undefined || bytes === null) { return ''; }
    if (bytes < 1024) { return bytes + ' B'; }
    if (bytes < 1024 * 1024) { return (bytes / 1024).toFixed(1) + ' KB'; }
    return (bytes / (1024 * 1024)).toFixed(1) + ' MB';
  }

  function applyTransform(save) {
    var state = states[selectedIndex];
    if (!state) { return; }
    if (scaleRange) { scaleRange.value = String(state.scale); }
    if (previewImage) {
      previewImage.style.transform = 'rotate(' + state.rotation + 'deg) scale(' + (state.scale / 100) + ')';
    }
    if (scaleValue) { scaleValue.textContent = state.scale + '%'; }
    if (rotationInput) { rotationInput.value = String(state.rotation); }
    if (save && settingInputs[state.index]) {
      settingInputs[state.index].value = JSON.stringify({scale: state.scale, rotation: state.rotation});
    }
  }

  function selectFile(index) {
    selectedIndex = index;
    var state = states[index];
    if (!state) { return; }
    for (var i = 0; i < rows.length; i++) {
      if (rows[i]) { rows[i].className = (i === index ? 'file-row active' : 'file-row'); }
    }
    previewImage.hidden = true;
    previewFrame.hidden = true;
    previewOpen.hidden = true;
    imageControls.hidden = true;
    previewFrame.src = '';
    var prefix = 'Showing ' + (index + 1) + ' of ' + states.length + ': ' + state.file.name + '. ';
    if (isImage(state.file)) {
      previewImage.src = state.url;
      previewImage.hidden = false;
      imageControls.hidden = false;
      applyTransform(false);
      previewStatus.textContent = prefix + 'Adjust size/rotation, then select another file to adjust it.';
    } else if (isPdf(state.file)) {
      if (state.previewUrl) {
        previewFrame.src = state.previewUrl;
        previewFrame.hidden = false;
        previewOpen.href = state.previewUrl;
        previewOpen.hidden = false;
        previewStatus.textContent = prefix + 'PDF preview only. Resize controls apply to images.';
      } else {
        previewStatus.textContent = prefix + 'Loading PDF preview...';
        loadPdfPreview(state, prefix);
      }
    } else {
      previewStatus.textContent = prefix + 'Preview is not available for this file type.';
    }
    previewStatus.hidden = false;
  }

  if (scaleRange) {
    scaleRange.addEventListener('input', function () {
      var state = states[selectedIndex];
      if (!state) { return; }
      state.scale = parseInt(scaleRange.value, 10);
      applyTransform(true);
    });
  }
  if (rotateLeft) {
    rotateLeft.addEventListener('click', function () {
      var state = states[selectedIndex];
      if (!state) { return; }
      state.rotation = (state.rotation + 270) % 360;
      applyTransform(true);
    });
  }
  if (rotateRight) {
    rotateRight.addEventListener('click', function () {
      var state = states[selectedIndex];
      if (!state) { return; }
      state.rotation = (state.rotation + 90) % 360;
      applyTransform(true);
    });
  }


  function loadPdfPreview(state, prefix) {
    if (state.previewUrl || state.previewLoading) { return; }
    state.previewLoading = true;
    stabilizeState(state).then(function () {
      var data = new FormData();
      data.append('file', state.file);
      return fetch('/preview-upload', {method: 'POST', body: data});
    })
      .then(function (res) {
        if (!res.ok) { throw new Error('Preview upload failed'); }
        return res.json();
      })
      .then(function (data) {
        state.previewLoading = false;
        if (!data || !data.url) { throw new Error('Preview upload failed'); }
        state.previewUrl = data.url;
        if (states[selectedIndex] === state) {
          previewFrame.src = state.previewUrl;
          previewFrame.hidden = false;
          previewOpen.href = state.previewUrl;
          previewOpen.hidden = false;
          previewStatus.textContent = prefix + 'PDF preview only. Resize controls apply to images.';
        }
      })
      .catch(function () {
        state.previewLoading = false;
        if (states[selectedIndex] === state) {
          previewStatus.textContent = prefix + 'Preview could not be loaded, but the file can still be sent to print.';
        }
      });
  }

  function rebuildSettings() {
    if (fileSettings) { fileSettings.innerHTML = ''; }
    settingInputs = [];
    if (fileSettings) {
      var ready = document.createElement('input');
      ready.type = 'hidden';
      ready.name = 'selection_ready';
      ready.value = '1';
      fileSettings.appendChild(ready);
    }
    for (var i = 0; i < states.length; i++) {
      states[i].index = i;
      var keep = document.createElement('input');
      keep.type = 'hidden';
      keep.name = 'keep_index';
      keep.value = String(i);
      if (fileSettings) { fileSettings.appendChild(keep); }

      var input = document.createElement('input');
      input.type = 'hidden';
      input.name = 'settings_' + i;
      input.value = JSON.stringify({scale: states[i].scale, rotation: states[i].rotation});
      if (fileSettings) { fileSettings.appendChild(input); }
      settingInputs.push(input);
    }
  }

  function buildRow(state, index) {
    var file = state.file;
    var row = document.createElement('div');
    row.className = 'file-row';

    var open = document.createElement('button');
    open.type = 'button';
    open.className = 'file-open';
    open.setAttribute('aria-label', 'Preview ' + file.name);

    var badge = document.createElement('span');
    badge.className = 'file-index';
    badge.textContent = String(index + 1);
    open.appendChild(badge);

    var detail = document.createElement('span');
    detail.className = 'file-detail';
    var nameSpan = document.createElement('span');
    nameSpan.className = 'file-name';
    nameSpan.textContent = file.name;
    var metaSpan = document.createElement('span');
    metaSpan.className = 'file-meta';
    var ext = (file.name.split('.').pop() || 'FILE').toUpperCase();
    if (isImage(file)) {
      metaSpan.textContent = 'Image • ' + formatBytes(file.size);
    } else if (isPdf(file)) {
      metaSpan.textContent = 'PDF • ' + formatBytes(file.size) + ' • preview';
    } else {
      metaSpan.textContent = ext + ' • ' + formatBytes(file.size) + ' • no preview';
    }
    detail.appendChild(nameSpan);
    detail.appendChild(metaSpan);
    open.appendChild(detail);

    if (isImage(file)) {
      var thumb = document.createElement('img');
      thumb.className = 'file-thumb';
      thumb.alt = '';
      thumb.onload = function () {
        metaSpan.textContent = 'Image • ' + thumb.naturalWidth + ' × ' + thumb.naturalHeight + ' • ' + formatBytes(file.size);
      };
      thumb.src = state.url;
      open.insertBefore(thumb, detail);
    } else {
      var icon = document.createElement('span');
      icon.className = 'file-thumb file-icon';
      icon.textContent = isPdf(file) ? 'PDF' : ext.slice(0, 4);
      open.insertBefore(icon, detail);
    }

    var view = document.createElement('span');
    view.className = 'file-view';
    view.textContent = 'VIEWING';
    open.appendChild(view);
    open.addEventListener('click', function () { selectFile(index); });

    var remove = document.createElement('button');
    remove.type = 'button';
    remove.className = 'file-remove';
    remove.setAttribute('aria-label', 'Remove ' + file.name);
    remove.title = 'Remove ' + file.name;
    remove.innerHTML = trashSvg;
    remove.addEventListener('click', function () { removeFile(index); });

    row.appendChild(open);
    row.appendChild(remove);
    return row;
  }

  function rebuildRows() {
    if (fileList) { fileList.innerHTML = ''; }
    buttons = [];
    rows = [];
    for (var i = 0; i < states.length; i++) {
      var row = buildRow(states[i], i);
      if (fileList) { fileList.appendChild(row); }
      rows.push(row);
      buttons.push(row.querySelector('.file-open'));
    }
    if (fileCount) { fileCount.textContent = String(states.length); }
  }

  function removeFile(index) {
    if (!states[index]) { return; }
    URL.revokeObjectURL(states[index].url);
    states.splice(index, 1);
    rebuildSettings();
    rebuildRows();
    syncFileInput();
    if (!states.length) {
      selectedIndex = 0;
      previewBox.classList.remove('show');
      if (selectionBox) { selectionBox.hidden = true; }
      previewImage.hidden = true;
      previewFrame.hidden = true;
      previewFrame.src = '';
      previewOpen.hidden = true;
      imageControls.hidden = true;
      previewStatus.hidden = true;
      return;
    }
    selectFile(Math.min(index, states.length - 1));
  }

  function clearPrevious() {
    for (var i = 0; i < states.length; i++) {
      if (states[i] && states[i].url) { URL.revokeObjectURL(states[i].url); }
    }
    states = [];
    buttons = [];
    rows = [];
    settingInputs = [];
    selectedIndex = 0;
    if (fileCount) { fileCount.textContent = '0'; }
    if (selectionBox) { selectionBox.hidden = true; }
    if (fileList) { fileList.innerHTML = ''; }
    if (fileSettings) { fileSettings.innerHTML = ''; }
  }

  if (fileInput) {
    fileInput.addEventListener('change', function () {
      clearPrevious();
      var chosen = fileInput.files ? Array.prototype.slice.call(fileInput.files) : [];
      if (!chosen.length) {
        previewBox.classList.remove('show');
        if (selectionBox) { selectionBox.hidden = true; }
        return;
      }
      previewBox.classList.add('show');
      if (selectionBox) { selectionBox.hidden = false; }
      for (var i = 0; i < chosen.length; i++) {
        var state = {
          index: i,
          file: chosen[i],
          url: URL.createObjectURL(chosen[i]),
          scale: 100,
          rotation: 0
        };
        states.push(state);
        // Snapshot immediately so gallery/camera URIs stay valid until upload.
        stabilizeState(state).then(syncFileInput);
      }
      rebuildSettings();
      rebuildRows();
      selectFile(0);
    });
  }

  if (fileInput && fileInput.form) {
    var uploadForm = fileInput.form;
    var readyToSubmit = false;
    uploadForm.addEventListener('submit', function (e) {
      if (readyToSubmit) { return; }
      if (!states.length) { return; }
      e.preventDefault();
      var waits = [];
      for (var i = 0; i < states.length; i++) {
        waits.push(stabilizeState(states[i]));
      }
      Promise.all(waits).then(function () {
        syncFileInput();
        readyToSubmit = true;
        if (typeof uploadForm.requestSubmit === 'function') {
          uploadForm.requestSubmit();
        } else {
          uploadForm.submit();
        }
      });
    });
  }
})();
</script>
</main></body></html>
"""


@app.errorhandler(RequestEntityTooLarge)
@app.errorhandler(413)
def upload_too_large(error):
    flash("File is too large. Please use a file under 100 MB or ask the shop attendant.")
    print("Upload too large:", error)
    return redirect(url_for("upload"))


@app.errorhandler(BadRequest)
@app.errorhandler(400)
def bad_upload(error):
    flash("The upload could not be read. Please try again, use a smaller file, or try another browser.")
    print("Bad upload request:", error)
    return redirect(url_for("upload"))


def get_lan_ip():
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
    except Exception:
        ip = "127.0.0.1"
    finally:
        s.close()
    return ip


def _ext(path):
    return Path(path).suffix.lower().lstrip(".")


IMAGE_EXTS = {"jpg", "jpeg", "png", "bmp", "gif", "tif", "tiff", "webp"}
WORD_DOC_EXTS = {"doc", "docx", "rtf", "odt", "txt", "pdf"}
PENDING_PREFIX = "EDIT_"


def _clean_options(opts):
    allowed = {
        "page_subset": {"", "odd", "even"},
        "color_mode": {"", "color", "monochrome"},
        "duplex": {"", "simplex", "duplexlong", "duplexshort"},
        "orientation": {"", "portrait", "landscape"},
        "paper_type": {"", "plain", "glossy", "matte", "photo"},
    }
    clean = {}
    for key, vals in allowed.items():
        val = (opts.get(key) or "").strip().lower()
        clean[key] = val if val in vals else ""
    page_range = (opts.get("page_range") or "").strip()
    # Allow only simple page-range characters to avoid malformed print settings.
    safe = "".join(ch for ch in page_range if ch.isdigit() or ch in ",- ").strip()
    clean["page_range"] = safe[:50]
    try:
        scale = int(opts.get("image_scale", 100))
    except (TypeError, ValueError):
        scale = 100
    clean["image_scale"] = max(25, min(100, scale))
    try:
        rotation = int(opts.get("image_rotation", 0))
    except (TypeError, ValueError):
        rotation = 0
    clean["image_rotation"] = rotation if rotation in {0, 90, 180, 270} else 0
    return clean


def print_file(path, copies, paper, options=None):
    options = _clean_options(options or {})
    ext = _ext(path)
    used = [Path(path)]
    if ext in SUMATRA_EXTS:
        _print_with_sumatra(path, copies, paper, options)
    elif ext in IMAGE_EXTS:
        image_path, rotated = _process_image_file(path, options)
        if rotated:
            used.append(image_path)
        _print_image(image_path, copies, paper, options)
    else:
        _print_with_default_app(path, copies, options)
    return used


def _build_sumatra_settings(paper, options):
    settings = [paper]
    page_range = options.get("page_range")
    page_subset = options.get("page_subset")
    if page_range:
        settings.append(page_range)
    elif page_subset in {"odd", "even"}:
        settings.append(page_subset)
    if options.get("color_mode") in {"color", "monochrome"}:
        settings.append(options["color_mode"])
    if options.get("duplex") in {"simplex", "duplexlong", "duplexshort"}:
        settings.append(options["duplex"])
    if options.get("orientation") in {"portrait", "landscape"}:
        settings.append(options["orientation"])
    # paper_type (glossy/matte/etc.) is printer-driver specific and not a Sumatra setting.
    # Join as a single -print-settings argument; Sumatra accepts comma-separated values.
    return ",".join(s for s in settings if s)


def _print_with_sumatra(path, copies, paper, options=None):
    # SumatraPDF is the recommended print engine for PDF/document formats it supports.
    # Install it or place SumatraPDF.exe beside this script.
    options = options or {}
    exe = str(SUMATRA) if SUMATRA.exists() else "SumatraPDF.exe"
    settings = _build_sumatra_settings(paper, options)
    for _ in range(copies):
        args = [exe, "-silent", "-print-to-default", "-print-settings", settings, str(path)]
        if PRINTER_NAME:
            args[2] = "-print-to"
            args.insert(3, PRINTER_NAME)
        subprocess.Popen(args, cwd=str(APP_DIR))


def _ps_escape(s):
    # Escape single quotes for PowerShell single-quoted strings.
    return str(s).replace("'", "''")


def _run_powershell(script, env=None):
    return subprocess.run(
        ["powershell", "-NoProfile", "-Command", script],
        cwd=str(APP_DIR),
        capture_output=True,
        text=True,
        env=env,
    )


# ---------- Edit-in-Word workflow ----------

def _clean_image_size(value):
    val = (value or "").strip().lower()
    return val if val in {"fit", "wide", "half"} else "fit"


def _new_stamp():
    return time.strftime("%Y%m%d-%H%M%S") + "-" + uuid.uuid4().hex[:6]


def _meta_path(token):
    if not token or not token.startswith(PENDING_PREFIX) or secure_filename(token) != token:
        return None
    path = UPLOAD_DIR / f"{token}.json"
    return path if path.is_file() else None


def _load_meta(token):
    path = _meta_path(token)
    if not path:
        return None
    try:
        meta = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    return meta if isinstance(meta, dict) else None


def _save_meta(token, meta):
    (UPLOAD_DIR / f"{token}.json").write_text(
        json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def _pending_items():
    items = []
    for path in sorted(UPLOAD_DIR.glob(f"{PENDING_PREFIX}*.json")):
        try:
            meta = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            continue
        if not isinstance(meta, dict) or meta.get("printed"):
            continue
        items.append({"token": path.stem, "meta": meta})
    return items


def _safe_upload_name(name):
    return Path(name).name == name and secure_filename(name) == name


def _delete_files_later(paths, delay=None):
    # Wait until the print app has finished reading the file, then remove it.
    # Retries handle Windows file locks (e.g., a document still open in Word).
    if delay is None:
        delay = DELETE_AFTER_SECONDS
    paths = [Path(p) for p in paths]

    def cleanup():
        if delay > 0:
            time.sleep(delay)
        for path in paths:
            for attempt in range(DELETE_RETRIES):
                try:
                    path.unlink(missing_ok=True)
                    break
                except OSError:
                    if attempt + 1 < DELETE_RETRIES:
                        time.sleep(DELETE_RETRY_SECONDS)

    threading.Thread(target=cleanup, daemon=True).start()


def _open_default_app(path):
    path_str = str(path)
    try:
        os.startfile(path_str, "open")
        return None
    except OSError:
        env = {**os.environ, "OPEN_FILE": path_str}
        proc = _run_powershell("Start-Process -FilePath $env:OPEN_FILE", env=env)
        if proc.returncode != 0:
            raise RuntimeError((proc.stderr or proc.stdout or "Could not open file.").strip())
        return None


def _open_in_word(path):
    # Open the file in Microsoft Word on this Windows PC using COM automation.
    # Falls back to the default app if Word is not installed or cannot open this type.
    env = {**os.environ, "WORD_FILE": str(path)}
    script = r"""
$ErrorActionPreference = 'Stop'
$path = $env:WORD_FILE
try {
  $word = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')
} catch {
  $word = New-Object -ComObject Word.Application
}
$word.Visible = $true
[void]$word.Documents.Open($path, $false, $false)
"""
    proc = _run_powershell(script, env=env)
    if proc.returncode == 0:
        return True, ""
    err = (proc.stderr or proc.stdout or "").strip()
    _open_default_app(path)
    return False, err


def _process_image_file(path, options):
    # Apply the rotation chosen on the phone. Print size scaling is applied later
    # by the printer/Word wrapper, so no pixels are lost here.
    rotation = int(options.get("image_rotation", 0) or 0)
    if rotation == 0:
        return path, False
    with PILImage.open(path) as img:
        img = ImageOps.exif_transpose(img)
        rotated = img.rotate(-rotation, expand=True, fillcolor="white")
        out_path = path.with_name(path.stem + "_rotated.png")
        if rotated.mode in ("RGBA", "P", "LA"):
            rgba = rotated.convert("RGBA")
            bg = PILImage.new("RGBA", rgba.size, "white")
            bg.alpha_composite(rgba)
            bg.convert("RGB").save(out_path, "PNG")
        else:
            rotated.convert("RGB").save(out_path, "PNG")
    return out_path, True


def _page_size_emu(paper):
    sizes = {
        "A4": (Inches(8.27), Inches(11.69)),
        "Letter": (Inches(8.5), Inches(11)),
        "Legal": (Inches(8.5), Inches(14)),
    }
    return sizes.get(paper, sizes["A4"])


def _make_word_doc_from_image(image_path, out_path, paper, options, image_size):
    # Put the image into a Word document so the attendant can resize/crop it in Word.
    doc = Document()
    section = doc.sections[0]
    page_w, page_h = _page_size_emu(paper)
    if options.get("orientation") == "landscape":
        page_w, page_h = page_h, page_w
        section.orientation = WD_ORIENT.LANDSCAPE
    else:
        section.orientation = WD_ORIENT.PORTRAIT
    section.page_width = page_w
    section.page_height = page_h
    section.top_margin = Inches(0.1)
    section.bottom_margin = Inches(0.1)
    section.left_margin = Inches(0.1)
    section.right_margin = Inches(0.1)
    section.header_distance = Inches(0)
    section.footer_distance = Inches(0)

    max_w = int(section.page_width - section.left_margin - section.right_margin)
    # Leave a tiny buffer so the inline image plus the paragraph mark never overflows to a second page.
    max_h = int(section.page_height - section.top_margin - section.bottom_margin - Inches(0.05))
    with PILImage.open(image_path) as im:
        img_w, img_h = im.size
    fraction = {"fit": 1.0, "wide": 0.9, "half": 0.5}.get(image_size, 1.0)
    scale = max(0.25, min(1.0, int(options.get("image_scale", 100) or 100) / 100))
    fraction *= scale
    width = int(max_w * fraction)
    height = int(width * img_h / img_w)
    if height > max_h:
        height = max_h
        width = int(height * img_w / img_h)

    para = doc.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    para.paragraph_format.space_before = 0
    para.paragraph_format.space_after = 0
    para.paragraph_format.line_spacing = 1.0
    para.add_run().add_picture(str(image_path), width=Emu(width), height=Emu(height))
    doc.save(out_path)


def _prepare_edit_file(path, paper, options, image_size):
    ext = _ext(path)
    files = [path]
    note = ""
    if ext in IMAGE_EXTS:
        image_path, rotated = _process_image_file(path, options)
        if rotated:
            files.append(image_path)
        docx_path = path.with_name(path.stem + "_word.docx")
        _make_word_doc_from_image(image_path, docx_path, paper, options, image_size)
        files.append(docx_path)
        print_path = docx_path
        print_type = "word_image"
        note = "Image was placed into a Word document for editing."
    elif ext in WORD_DOC_EXTS:
        print_path = path
        print_type = "word"
    else:
        print_path = path
        print_type = "default"
        note = "This file type may open in its default app instead of Word."
    return print_path, files, print_type, note


def _print_with_default_app(path, copies, options=None):
    # For formats like DOCX/XLSX, delegate to the Windows default app's print verb.
    # This uses the app's normal print behavior; paper size/printer selection may be limited.
    # Advanced options (odd/even, duplex, color, etc.) are not controllable here.
    _ = options
    path_str = str(path)
    last_err = None
    for _ in range(copies):
        env = {**os.environ, "PRINT_FILE": path_str, "PRINT_PRINTER": PRINTER_NAME}
        if PRINTER_NAME:
            # PrintTo lets us target a specific printer when the app supports it.
            cmd = "$ErrorActionPreference='Stop'; Start-Process -FilePath $env:PRINT_FILE -Verb PrintTo -ArgumentList $env:PRINT_PRINTER"
        else:
            cmd = "$ErrorActionPreference='Stop'; Start-Process -FilePath $env:PRINT_FILE -Verb Print"
        proc = _run_powershell(cmd, env=env)
        if proc.returncode != 0:
            last_err = (proc.stderr or proc.stdout or "").strip()
            # Fall back to shell print verb when PrintTo isn't supported by the app.
            if PRINTER_NAME:
                proc2 = _run_powershell("$ErrorActionPreference='Stop'; Start-Process -FilePath $env:PRINT_FILE -Verb Print", env=env)
                if proc2.returncode == 0:
                    continue
                last_err = (proc2.stderr or proc2.stdout or last_err).strip()
            # Last resort for default-printer case.
            if not PRINTER_NAME:
                try:
                    os.startfile(path_str, "print")
                    continue
                except OSError as e:
                    last_err = str(e)
            raise RuntimeError(last_err or "Printing failed via default app.")
    return None


def _print_image(path, copies, paper, options=None):
    # Print images via the built-in .NET printing API (no shell "print" verb association needed).
    # This works even when image file types have no Print/PrintTo verb registered.
    options = options or {}
    path_ps = _ps_escape(path)
    printer_ps = _ps_escape(PRINTER_NAME)
    paper_ps = _ps_escape(paper)
    color_mode = _ps_escape(options.get("color_mode", ""))
    orientation = _ps_escape(options.get("orientation", ""))
    paper_type = _ps_escape(options.get("paper_type", ""))
    copies_n = int(copies)
    scale = max(0.25, min(1.0, int(options.get("image_scale", 100) or 100) / 100))
    script = rf"""
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$path = '{path_ps}'
$printer = '{printer_ps}'
$paper = '{paper_ps}'
$colorMode = '{color_mode}'
$orientation = '{orientation}'
$paperType = '{paper_type}'
$copies = {copies_n}
$scale = {scale}
$img = [System.Drawing.Image]::FromFile($path)
$doc = New-Object System.Drawing.Printing.PrintDocument
if ($printer -ne '') {{ $doc.PrinterSettings.PrinterName = $printer }}
$doc.PrinterSettings.Copies = $copies
# Zero document margins so fit-to-page uses the full printable page area.
$doc.DefaultPageSettings.Margins = New-Object System.Drawing.Printing.Margins(0, 0, 0, 0)
if ($colorMode -eq 'color') {{ $doc.DefaultPageSettings.Color = $true }}
elseif ($colorMode -eq 'monochrome') {{ $doc.DefaultPageSettings.Color = $false }}
if ($orientation -eq 'landscape') {{ $doc.DefaultPageSettings.Landscape = $true }}
elseif ($orientation -eq 'portrait') {{ $doc.DefaultPageSettings.Landscape = $false }}
foreach ($ps in $doc.PrinterSettings.PaperSizes) {{
  if ($ps.Kind.ToString() -eq $paper) {{ $doc.DefaultPageSettings.PaperSize = $ps; break }}
}}
# Best-effort paper/media type selection (driver-specific names vary).
if ($paperType -ne '') {{
  $want = switch ($paperType) {{
    'glossy' {{ 'gloss|photo' }}
    'photo'  {{ 'photo|gloss' }}
    'matte'  {{ 'matte' }}
    'plain'  {{ 'plain|normal' }}
    default  {{ '' }}
  }}
  if ($want -ne '') {{
    foreach ($ms in $doc.PrinterSettings.PaperSources) {{
      $n = $ms.SourceName.ToLower()
      if ($n -match $want) {{ $doc.DefaultPageSettings.PaperSource = $ms; break }}
    }}
  }}
}}
$doc.add_PrintPage({{
  param($sender, $e)
  $imgSize = $img.Size
  # VisibleClipBounds is the printer's full printable area (hard margins only).
  $bounds = $e.Graphics.VisibleClipBounds
  if ($bounds.Width -le 0 -or $bounds.Height -le 0) {{ $bounds = $e.MarginBounds }}
  $ratio = [Math]::Min($bounds.Width / $imgSize.Width, $bounds.Height / $imgSize.Height) * $scale
  $w = [single]($imgSize.Width * $ratio)
  $h = [single]($imgSize.Height * $ratio)
  $x = $bounds.Left + [single](($bounds.Width - $w) / 2)
  $y = $bounds.Top + [single](($bounds.Height - $h) / 2)
  $e.Graphics.DrawImage($img, $x, $y, $w, $h)
  $e.HasMorePages = $false
}})
try {{ $doc.Print() }} finally {{ $doc.Dispose(); $img.Dispose() }}
"""
    proc = _run_powershell(script)
    if proc.returncode != 0:
        err = (proc.stderr or proc.stdout or "").strip()
        raise RuntimeError(err or "Image printing failed.")


def _cleanup_previews():
    cutoff = time.time() - PREVIEW_TTL_SECONDS
    for path in PREVIEW_DIR.iterdir():
        try:
            if path.is_file() and path.stat().st_mtime < cutoff:
                path.unlink(missing_ok=True)
        except OSError:
            pass


@app.route("/preview-upload", methods=["POST"])
def preview_upload():
    f = request.files.get("file")
    if not f or not f.filename:
        return jsonify({"error": "No file"}), 400
    if _ext(f.filename) != "pdf":
        return jsonify({"error": "Only PDF previews are supported"}), 400
    _cleanup_previews()
    saved_name = f"{uuid.uuid4().hex}.pdf"
    try:
        f.save(PREVIEW_DIR / saved_name)
    except OSError:
        return jsonify({"error": "Could not save preview"}), 500
    return jsonify({"url": url_for("preview_file", name=saved_name)})


@app.route("/preview/<path:name>")
def preview_file(name):
    if not _safe_upload_name(name) or not (PREVIEW_DIR / name).is_file():
        return "Preview not found", 404
    return send_from_directory(PREVIEW_DIR, name, mimetype="application/pdf")


@app.route("/logo.png")
def logo():
    return send_from_directory(APP_DIR, "logo.png")


@app.route("/pending/<token>/open", methods=["POST"])
def pending_open(token):
    meta = _load_meta(token)
    if not meta:
        flash("Pending file not found.")
        return redirect(url_for("upload"))
    names = meta.get("files") or []
    print_name = meta.get("print_path") or (names[0] if names else "")
    if not _safe_upload_name(print_name):
        flash("Pending file name is invalid.")
        return redirect(url_for("upload"))
    path = UPLOAD_DIR / print_name
    if not path.is_file():
        flash("Pending file is missing. It may have been deleted.")
        return redirect(url_for("upload"))
    try:
        opened_in_word, err = _open_in_word(path)
        if opened_in_word:
            flash(f"Opened in Word: {meta.get('original_name', print_name)}. Edit and save it, then press Print.")
        else:
            flash(f"Opened in the default app (Word did not open this file): {meta.get('original_name', print_name)}. Edit and save it, then press Print.")
            if err:
                print("Word open fallback:", err)
    except Exception as e:
        flash("Could not open the file for editing. Please tell the shop attendant.")
        print("Open-for-edit error:", e)
    return redirect(url_for("upload"))


@app.route("/pending/<token>/print", methods=["POST"])
def pending_print(token):
    meta = _load_meta(token)
    if not meta:
        flash("Pending file not found.")
        return redirect(url_for("upload"))
    names = meta.get("files") or []
    print_name = meta.get("print_path") or (names[0] if names else "")
    if not _safe_upload_name(print_name) or not (UPLOAD_DIR / print_name).is_file():
        flash("Pending file is missing. It may have been deleted.")
        return redirect(url_for("upload"))
    copies = max(1, min(999, int(meta.get("copies", 1))))
    paper = meta.get("paper", "A4")
    if paper not in {"A4", "Letter", "Legal"}:
        paper = "A4"
    options = _clean_options(meta.get("options") or {})
    try:
        used = print_file(UPLOAD_DIR / print_name, copies, paper, options)
        meta["printed"] = True
        meta["printed_at"] = time.strftime("%Y-%m-%d %H:%M:%S")
        _save_meta(token, meta)
        to_delete = [
            UPLOAD_DIR / name for name in (meta.get("files") or [])
            if _safe_upload_name(name)
        ]
        existing = {p.name for p in to_delete}
        for path in used:
            if _safe_upload_name(path.name) and path.name not in existing:
                to_delete.append(path)
                existing.add(path.name)
        meta_path = _meta_path(token)
        if meta_path:
            to_delete.append(meta_path)
        _delete_files_later(to_delete)
        flash(f"Printed: {meta.get('original_name', print_name)} ({copies} copy/copies). Files will be removed shortly.")
    except Exception as e:
        flash("Printing failed. Please tell the shop attendant.")
        print("Pending print error:", e)
    return redirect(url_for("upload"))


@app.route("/pending/<token>/delete", methods=["POST"])
def pending_delete(token):
    meta = _load_meta(token)
    if not meta:
        flash("Pending file not found.")
        return redirect(url_for("upload"))
    removed = True
    for name in meta.get("files") or []:
        if not _safe_upload_name(name):
            removed = False
            continue
        try:
            (UPLOAD_DIR / name).unlink(missing_ok=True)
        except OSError as e:
            removed = False
            print("Delete error:", e)
    meta_path = _meta_path(token)
    if meta_path:
        try:
            meta_path.unlink(missing_ok=True)
        except OSError as e:
            removed = False
            print("Delete meta error:", e)
    flash("Pending file deleted." if removed else "Some files could not be deleted (they may be open in Word).")
    return redirect(url_for("upload"))


@app.route("/", methods=["GET", "POST"])
def upload():
    if request.method == "POST":
        all_uploaded = request.files.getlist("files") or request.files.getlist("file")
        if request.form.get("selection_ready") == "1":
            keep = set()
            for value in request.form.getlist("keep_index"):
                try:
                    keep.add(int(value))
                except (TypeError, ValueError):
                    pass
            uploaded = [
                (i, f) for i, f in enumerate(all_uploaded)
                if i in keep and f and f.filename
            ]
        else:
            uploaded = [
                (i, f) for i, f in enumerate(all_uploaded)
                if f and f.filename
            ]
        if not uploaded:
            flash("Choose at least one file first.")
            return redirect(url_for("upload"))

        try:
            copies = max(1, min(999, int(request.form.get("copies", "1"))))
        except ValueError:
            copies = 1
        paper = request.form.get("paper", "A4")
        if paper not in {"A4", "Letter", "Legal"}:
            paper = "A4"
        base_options = _clean_options({
            "page_subset": request.form.get("page_subset", ""),
            "color_mode": request.form.get("color_mode", ""),
            "duplex": request.form.get("duplex", ""),
            "orientation": request.form.get("orientation", ""),
            "paper_type": request.form.get("paper_type", ""),
            "page_range": request.form.get("page_range", ""),
            "image_scale": request.form.get("image_scale", "100"),
            "image_rotation": request.form.get("image_rotation", "0"),
        })
        edit_word = request.form.get("edit_word") == "1"
        image_size = _clean_image_size(request.form.get("image_word_size", "fit"))

        def options_for(index):
            raw = request.form.get(f"settings_{index}", "")
            data = {}
            if raw:
                try:
                    parsed = json.loads(raw)
                except (TypeError, ValueError):
                    parsed = None
                if isinstance(parsed, dict):
                    data = parsed
            opts = dict(base_options)
            opts["image_scale"] = data.get("scale", base_options.get("image_scale", 100))
            opts["image_rotation"] = data.get("rotation", base_options.get("image_rotation", 0))
            return _clean_options(opts)

        sent = []
        prepared = []
        opened_notes = []
        prep_notes = set()
        skipped = []
        failed = []

        for index, f in uploaded:
            original_name = f.filename
            name = secure_filename(original_name)
            ext = _ext(name)
            if not ext or ext not in ALLOWED:
                skipped.append(original_name)
                continue
            options = options_for(index)
            stamp = _new_stamp()
            saved_name = f"{PENDING_PREFIX}{stamp}_{name}" if edit_word else f"{stamp}_{name}"
            path = UPLOAD_DIR / saved_name
            try:
                f.save(path)
            except Exception as e:
                failed.append(name)
                print("Save upload error:", e)
                continue

            if edit_word:
                try:
                    print_path, files, print_type, prep_note = _prepare_edit_file(
                        path, paper, options, image_size
                    )
                    meta = {
                        "original_name": name,
                        "files": [p.name for p in files],
                        "print_path": print_path.name,
                        "print_type": print_type,
                        "copies": copies,
                        "paper": paper,
                        "options": options,
                        "image_size": image_size,
                        "created_at": time.strftime("%Y-%m-%d %H:%M:%S"),
                        "printed": False,
                    }
                    _save_meta(saved_name, meta)
                except Exception as e:
                    failed.append(name)
                    print("Edit preparation error:", e)
                    try:
                        path.unlink(missing_ok=True)
                    except OSError:
                        pass
                    continue
                prepared.append(name)
                if prep_note:
                    prep_notes.add(prep_note)
                try:
                    opened_in_word, err = _open_in_word(print_path)
                    opened_notes.append((name, opened_in_word, err))
                except Exception as e:
                    opened_notes.append((name, False, str(e)))
                    print("Open-for-edit error:", e)
            else:
                try:
                    used = print_file(path, copies, paper, options)
                    _delete_files_later(used)
                    sent.append((name, ext))
                except Exception as e:
                    failed.append(name)
                    print("Print error:", e)

        if skipped:
            flash("Skipped unsupported file type(s): " + ", ".join(skipped[:5]))
        if sent:
            note = ""
            if any(ext not in SUMATRA_EXTS for _, ext in sent):
                note = " Some files were printed via the default app; advanced options may be limited."
            flash(f"Submitted {len(sent)} file(s).{note} Files will be removed shortly after printing.")
        if prepared:
            flash("Opened " + str(len(prepared)) + " file(s) for editing: " + ", ".join(prepared[:5]) + ". Edit and save them, then press Print in the waiting list.")
            if any(not ok for _, ok, _ in opened_notes):
                flash("Some files opened in the default app because Word could not open them.")
        for note in prep_notes:
            flash(note)
        if failed:
            flash("Could not process: " + ", ".join(failed[:5]) + ". Please tell the shop attendant.")
        if not sent and not prepared:
            flash("No supported files were submitted.")
        return redirect(url_for("upload"))
    logo_url = url_for("logo") if (APP_DIR / "logo.png").exists() else None
    return render_template_string(PAGE, accept=ACCEPT, logo_url=logo_url, pending=_pending_items())


if __name__ == "__main__":
    ip = get_lan_ip()
    print("\n iPRINT iCARE Phone-to-USB-Printer")
    print(f"On the same Wi-Fi, open this on your phone: http://{ip}:5000")
    print("Keep this window open while accepting print jobs. Ctrl+C stops the server.\n")
    app.run(host="0.0.0.0", port=5000, debug=False)
