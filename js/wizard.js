/**
 * Safety Program Builder — Wizard Engine
 *
 * Generic step-driven form runtime. Each program supplies:
 *   - A schema (steps, fields, repeaters)
 *   - A preview renderer (state -> HTML string)
 *   - A docx renderer (state -> docx Document object)
 *
 * The engine handles state, persistence, navigation, and field rendering.
 */

export class WizardEngine {
  constructor({ schema, mountSelector, previewSelector, storageKey, renderPreview, buildDocx, downloadFilename }) {
    this.schema = schema;
    this.mount = document.querySelector(mountSelector);
    this.preview = document.querySelector(previewSelector);
    this.storageKey = storageKey;
    this.renderPreview = renderPreview;
    this.buildDocx = buildDocx;
    this.downloadFilename = downloadFilename;
    this.currentStep = 0;
    this.state = this.loadState();
  }

  /* ---------- State persistence ---------- */
  loadState() {
    try {
      const raw = localStorage.getItem(this.storageKey);
      if (raw) return JSON.parse(raw);
    } catch (e) { /* fall through */ }
    return this.defaultState();
  }

  defaultState() {
    const state = {};
    for (const step of this.schema.steps) {
      for (const field of step.fields || []) {
        state[field.id] = field.default ?? this.defaultForType(field);
      }
    }
    return state;
  }

  defaultForType(field) {
    switch (field.type) {
      case "checkbox-group": return [];
      case "repeater": return [];
      case "number": return "";
      default: return "";
    }
  }

  saveState() {
    try {
      localStorage.setItem(this.storageKey, JSON.stringify(this.state));
    } catch (e) { /* localStorage may be unavailable */ }
  }

  resetState() {
    if (!confirm("Reset this builder? All entered information will be cleared.")) return;
    this.state = this.defaultState();
    this.saveState();
    this.currentStep = 0;
    this.render();
  }

  /* ---------- Render ---------- */
  render() {
    this.renderWizard();
    this.renderPreviewPane();
  }

  renderWizard() {
    const step = this.schema.steps[this.currentStep];
    const stepPills = this.schema.steps.map((s, i) => {
      const cls = i === this.currentStep ? "active" : (i < this.currentStep ? "complete" : "");
      return `<button class="step-pill ${cls}" data-step="${i}">${i + 1}. ${escapeHtml(s.title)}</button>`;
    }).join("");

    const fieldsHtml = (step.fields || []).map(f => this.renderField(f)).join("");
    const citation = step.citation
      ? `<div class="citation">${escapeHtml(step.citation)}</div>`
      : "";
    const hint = step.hint ? `<p class="step-hint">${escapeHtml(step.hint)}</p>` : "";

    this.mount.innerHTML = `
      <div class="wizard-header">
        <h2>${escapeHtml(this.schema.title)}</h2>
        <div class="crumbs"><a href="../index.html">&larr; All programs</a></div>
      </div>
      <div class="wizard-steps">${stepPills}</div>
      <div class="wizard-body">
        <div class="wizard-step">
          <h3>${escapeHtml(step.title)}</h3>
          ${hint}
          ${citation}
          ${fieldsHtml}
        </div>
      </div>
      <div class="wizard-footer">
        <div>
          <button class="btn btn-secondary" data-action="reset">Reset</button>
        </div>
        <div style="display:flex; gap:8px;">
          <button class="btn btn-secondary" data-action="prev" ${this.currentStep === 0 ? "disabled" : ""}>&larr; Back</button>
          ${this.currentStep === this.schema.steps.length - 1
            ? `<button class="btn btn-gold" data-action="download">Download .docx</button>`
            : `<button class="btn btn-primary" data-action="next">Next &rarr;</button>`}
        </div>
      </div>
    `;

    this.attachListeners();
  }

  renderField(field) {
    const val = this.state[field.id];
    const help = field.help ? `<div class="help">${escapeHtml(field.help)}</div>` : "";

    switch (field.type) {
      case "text":
      case "date":
      case "email":
      case "tel":
      case "number":
        return `
          <div class="field">
            <label for="${field.id}">${escapeHtml(field.label)}${field.required ? ' <span style="color:#b1370c">*</span>' : ""}</label>
            <input type="${field.type}" id="${field.id}" data-field="${field.id}"
              value="${escapeAttr(val ?? "")}"
              ${field.placeholder ? `placeholder="${escapeAttr(field.placeholder)}"` : ""} />
            ${help}
          </div>`;

      case "textarea":
        return `
          <div class="field">
            <label for="${field.id}">${escapeHtml(field.label)}</label>
            <textarea id="${field.id}" data-field="${field.id}"
              ${field.placeholder ? `placeholder="${escapeAttr(field.placeholder)}"` : ""}
              ${field.rows ? `rows="${field.rows}"` : ""}>${escapeHtml(val ?? "")}</textarea>
            ${help}
          </div>`;

      case "select":
        return `
          <div class="field">
            <label for="${field.id}">${escapeHtml(field.label)}</label>
            <select id="${field.id}" data-field="${field.id}">
              ${field.options.map(opt => {
                const v = typeof opt === "string" ? opt : opt.value;
                const l = typeof opt === "string" ? opt : opt.label;
                return `<option value="${escapeAttr(v)}" ${val === v ? "selected" : ""}>${escapeHtml(l)}</option>`;
              }).join("")}
            </select>
            ${help}
          </div>`;

      case "checkbox-group":
        return `
          <div class="field">
            <label>${escapeHtml(field.label)}</label>
            <div class="checkbox-group">
              ${field.options.map(opt => {
                const v = typeof opt === "string" ? opt : opt.value;
                const l = typeof opt === "string" ? opt : opt.label;
                const checked = Array.isArray(val) && val.includes(v) ? "checked" : "";
                return `<label class="checkbox-row">
                  <input type="checkbox" data-field="${field.id}" data-checkbox-value="${escapeAttr(v)}" ${checked} />
                  <span>${escapeHtml(l)}</span>
                </label>`;
              }).join("")}
            </div>
            ${help}
          </div>`;

      case "repeater":
        return this.renderRepeater(field, val);

      default:
        return `<div class="field">Unknown field type: ${escapeHtml(field.type)}</div>`;
    }
  }

  renderRepeater(field, items) {
    const list = Array.isArray(items) ? items : [];
    const itemsHtml = list.map((item, idx) => {
      const subfields = field.fields.map(sub => {
        const subVal = item[sub.id] ?? "";
        if (sub.type === "textarea") {
          return `
            <div class="field">
              <label>${escapeHtml(sub.label)}</label>
              <textarea data-repeater="${field.id}" data-index="${idx}" data-subfield="${sub.id}"
                ${sub.placeholder ? `placeholder="${escapeAttr(sub.placeholder)}"` : ""}
                ${sub.rows ? `rows="${sub.rows}"` : "rows=\"2\""}>${escapeHtml(subVal)}</textarea>
            </div>`;
        }
        if (sub.type === "select") {
          return `
            <div class="field">
              <label>${escapeHtml(sub.label)}</label>
              <select data-repeater="${field.id}" data-index="${idx}" data-subfield="${sub.id}">
                ${sub.options.map(opt => {
                  const v = typeof opt === "string" ? opt : opt.value;
                  const l = typeof opt === "string" ? opt : opt.label;
                  return `<option value="${escapeAttr(v)}" ${subVal === v ? "selected" : ""}>${escapeHtml(l)}</option>`;
                }).join("")}
              </select>
            </div>`;
        }
        return `
          <div class="field">
            <label>${escapeHtml(sub.label)}</label>
            <input type="${sub.type || "text"}" data-repeater="${field.id}" data-index="${idx}" data-subfield="${sub.id}"
              value="${escapeAttr(subVal)}"
              ${sub.placeholder ? `placeholder="${escapeAttr(sub.placeholder)}"` : ""} />
          </div>`;
      }).join("");
      return `
        <div class="repeater-item">
          <div class="item-label">${escapeHtml(field.itemLabel || "Item")} ${idx + 1}</div>
          <button class="remove-btn" data-action="remove-repeater" data-field="${field.id}" data-index="${idx}" title="Remove">&times;</button>
          ${subfields}
        </div>`;
    }).join("");

    return `
      <div class="field">
        <label>${escapeHtml(field.label)}</label>
        ${field.help ? `<div class="help" style="margin-bottom:8px">${escapeHtml(field.help)}</div>` : ""}
        ${itemsHtml}
        <button class="add-btn" data-action="add-repeater" data-field="${field.id}">+ Add ${escapeHtml(field.itemLabel || "item")}</button>
      </div>`;
  }

  renderPreviewPane() {
    const html = this.renderPreview(this.state, this.schema);
    this.preview.innerHTML = `
      <div class="preview-toolbar">
        <h3>Live Preview</h3>
        <div class="actions">
          <button class="btn btn-secondary" data-action="print">Print / PDF</button>
          <button class="btn btn-gold" data-action="download">Download .docx</button>
        </div>
      </div>
      <div class="preview-body">${html}</div>
    `;

    this.preview.querySelector('[data-action="print"]').addEventListener("click", () => this.handlePrint());
    this.preview.querySelector('[data-action="download"]').addEventListener("click", () => this.handleDownload());
  }

  /* ---------- Event handlers ---------- */
  attachListeners() {
    // Step pills
    this.mount.querySelectorAll("[data-step]").forEach(btn => {
      btn.addEventListener("click", e => {
        this.currentStep = parseInt(e.currentTarget.dataset.step, 10);
        this.render();
      });
    });

    // Footer buttons
    this.mount.querySelectorAll("[data-action]").forEach(btn => {
      const action = btn.dataset.action;
      btn.addEventListener("click", e => {
        e.preventDefault();
        if (action === "next") this.next();
        else if (action === "prev") this.prev();
        else if (action === "reset") this.resetState();
        else if (action === "download") this.handleDownload();
        else if (action === "add-repeater") this.addRepeaterItem(btn.dataset.field);
        else if (action === "remove-repeater") this.removeRepeaterItem(btn.dataset.field, parseInt(btn.dataset.index, 10));
      });
    });

    // Simple fields
    this.mount.querySelectorAll("[data-field]").forEach(el => {
      const fieldId = el.dataset.field;
      if (el.type === "checkbox") {
        el.addEventListener("change", () => {
          const val = el.dataset.checkboxValue;
          const arr = Array.isArray(this.state[fieldId]) ? [...this.state[fieldId]] : [];
          if (el.checked) {
            if (!arr.includes(val)) arr.push(val);
          } else {
            const idx = arr.indexOf(val);
            if (idx >= 0) arr.splice(idx, 1);
          }
          this.state[fieldId] = arr;
          this.saveAndRefreshPreview();
        });
      } else {
        el.addEventListener("input", () => {
          this.state[fieldId] = el.value;
          this.saveAndRefreshPreview();
        });
      }
    });

    // Repeater subfields
    this.mount.querySelectorAll("[data-repeater]").forEach(el => {
      const repField = el.dataset.repeater;
      const idx = parseInt(el.dataset.index, 10);
      const sub = el.dataset.subfield;
      el.addEventListener("input", () => {
        if (!Array.isArray(this.state[repField])) this.state[repField] = [];
        if (!this.state[repField][idx]) this.state[repField][idx] = {};
        this.state[repField][idx][sub] = el.value;
        this.saveAndRefreshPreview();
      });
    });
  }

  saveAndRefreshPreview() {
    this.saveState();
    this.renderPreviewPane();
  }

  next() {
    if (this.currentStep < this.schema.steps.length - 1) {
      this.currentStep++;
      this.render();
    }
  }

  prev() {
    if (this.currentStep > 0) {
      this.currentStep--;
      this.render();
    }
  }

  addRepeaterItem(fieldId) {
    const field = this.findField(fieldId);
    if (!field) return;
    if (!Array.isArray(this.state[fieldId])) this.state[fieldId] = [];
    const blank = {};
    for (const sub of field.fields) blank[sub.id] = sub.default ?? "";
    this.state[fieldId].push(blank);
    this.saveState();
    this.render();
  }

  removeRepeaterItem(fieldId, idx) {
    if (!Array.isArray(this.state[fieldId])) return;
    this.state[fieldId].splice(idx, 1);
    this.saveState();
    this.render();
  }

  findField(id) {
    for (const step of this.schema.steps) {
      for (const f of step.fields || []) {
        if (f.id === id) return f;
      }
    }
    return null;
  }

  /* ---------- Output ---------- */
  handlePrint() {
    const html = this.renderPreview(this.state, this.schema);
    const win = window.open("", "_blank");
    win.document.write(`
      <!DOCTYPE html><html><head><meta charset="utf-8"><title>${escapeHtml(this.schema.title)}</title>
      <style>
        body { font-family: "Times New Roman", serif; font-size: 12pt; max-width: 7.5in; margin: 0.75in auto; line-height: 1.5; }
        h1 { font-size: 18pt; text-align: center; color: #0f2742; }
        h2 { font-size: 14pt; color: #0f2742; border-bottom: 2px solid #0f2742; padding-bottom: 4pt; margin-top: 18pt; }
        h3 { font-size: 12pt; color: #0f2742; margin-top: 14pt; }
        h4 { font-size: 11pt; margin-top: 10pt; }
        table { border-collapse: collapse; width: 100%; margin: 10pt 0; font-size: 10.5pt; }
        th, td { border: 1px solid #333; padding: 6pt 8pt; text-align: left; vertical-align: top; }
        th { background: #e8eef5; }
        .doc-title-block { text-align: center; margin-bottom: 24pt; padding-bottom: 16pt; border-bottom: 3px double #0f2742; }
        .citation-block { background: #f5f5f5; border-left: 3px solid #0f2742; padding: 6pt 10pt; margin: 8pt 0; font-size: 10pt; font-family: Arial, sans-serif; }
        ul, ol { margin-left: 22pt; }
      </style></head><body>${html}</body></html>
    `);
    win.document.close();
    setTimeout(() => win.print(), 300);
  }

  async handleDownload() {
    try {
      this.toast("Building Word document…", "info");
      const blob = await this.buildDocx(this.state, this.schema);
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = this.downloadFilename(this.state);
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      this.toast("Downloaded.", "success");
    } catch (err) {
      console.error(err);
      this.toast("Failed to build document: " + err.message, "error");
    }
  }

  toast(msg, kind = "info") {
    let el = document.querySelector(".toast");
    if (!el) {
      el = document.createElement("div");
      el.className = "toast";
      document.body.appendChild(el);
    }
    el.textContent = msg;
    el.className = "toast show " + (kind || "");
    clearTimeout(this._toastTimer);
    this._toastTimer = setTimeout(() => {
      el.className = "toast " + (kind || "");
    }, 2400);
  }
}

/* ---------- Utility ---------- */
export function escapeHtml(s) {
  if (s === null || s === undefined) return "";
  return String(s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

export function escapeAttr(s) {
  return escapeHtml(s);
}

/** Convert plain text with newlines into <p> blocks for the preview. */
export function paragraphs(text) {
  if (!text) return "";
  return String(text)
    .split(/\n\s*\n/)
    .map(p => `<p>${escapeHtml(p).replace(/\n/g, "<br>")}</p>`)
    .join("");
}

/** Split a multiline textarea value into an array of trimmed lines (drops blanks). */
export function lines(text) {
  if (!text) return [];
  return String(text).split(/\r?\n/).map(s => s.trim()).filter(Boolean);
}
