import React, { useState } from "react";
import { createRoot } from "react-dom/client";
import { CheckCircle2, Download, ExternalLink, FileText, Loader2, Upload } from "lucide-react";
import "./styles.css";

const API_BASE = import.meta.env.VITE_API_BASE || "http://127.0.0.1:8000";

const T = {
  title: "\u8bba\u6587\u683c\u5f0f\u4fee\u8ba2",
  profile: "\u9ed8\u8ba4\u89c4\u8303\uff1a\u5357\u4eac\u4fe1\u606f\u5de5\u7a0b\u5927\u5b66\u672c\u79d1\u6bd5\u4e1a\u8bba\u6587\uff08\u8bbe\u8ba1\uff09",
  headingGuideTitle: "\u8f93\u5165\u6807\u9898\u8981\u6c42",
  headingGuide: "\u4e00\u7ea7\uff1a\u7b2c1\u7ae0 \u7eea\u8bba\uff1b\u4e8c\u7ea7\uff1a1.1 \u7814\u7a76\u80cc\u666f\uff1b\u4e09\u7ea7\uff1a1.1.1 \u7814\u7a76\u5185\u5bb9\u3002\u7f16\u53f7\u548c\u6807\u9898\u95f4\u9700\u4e00\u4e2a\u7a7a\u683c\uff0c\u4e0d\u5efa\u8bae\u6df7\u7528\u201c\u4e00\u3001\u201d\u201c\uff08\u4e00\uff09\u201d\u201c\u7b2c\u4e00\u8282\u201d\u3002\u76ee\u5f55\u6700\u591a\u5217\u5230\u4e09\u7ea7\uff0c\u76ee\u5f55\u540e\u9700\u5206\u9875\u3002",
  choose: "\u9009\u62e9 DOCX \u8bba\u6587",
  analyze: "\u68c0\u6d4b\u683c\u5f0f",
  apply: "\u786e\u8ba4\u5e76\u751f\u6210\u4fee\u8ba2\u540e\u65b0\u6587\u4ef6",
  result: "\u68c0\u6d4b\u7ed3\u679c",
  fixable: "\u53ef\u81ea\u52a8\u4fee\u8ba2",
  status: "\u72b6\u6001",
  preview: "\u6587\u6863\u9884\u89c8",
  changes: "\u5b9e\u9645\u4fee\u6539",
  expected: "\u671f\u671b",
  actual: "\u5f53\u524d",
  manual: "\u9700\u4eba\u5de5\u5904\u7406",
  canFix: "\u53ef\u4fee\u8ba2",
  original: "\u539f\u6587\u4ef6",
  revised: "\u4fee\u8ba2\u540e\u65b0\u6587\u4ef6",
  downloadOriginal: "\u4e0b\u8f7d\u539f\u6587\u4ef6",
  downloadRevised: "\u4e0b\u8f7d\u4fee\u8ba2\u540e\u6587\u4ef6",
  openOriginal: "\u5728 WPS/Word \u4e2d\u6253\u5f00\u539f\u6587\u4ef6",
  openRevised: "\u5728 WPS/Word \u4e2d\u6253\u5f00\u4fee\u8ba2\u540e\u6587\u4ef6",
  openCompare: "\u540c\u65f6\u6253\u5f00\u539f\u6587\u548c\u4fee\u8ba2\u540e\u6587\u4ef6",
  noDoc: "\u4e0a\u4f20 DOCX \u540e\u5c06\u663e\u793a\u683c\u5f0f\u95ee\u9898\u3001\u4fee\u8ba2\u8bb0\u5f55\u548c\u6587\u6863\u6587\u672c\u9884\u89c8\u3002",
  noChanges: "\u5c1a\u672a\u751f\u6210\u4fee\u8ba2\u540e\u6587\u4ef6\u3002",
  noAutoChange: "\u8fd9\u7c7b\u95ee\u9898\u4e0d\u4f1a\u81ea\u52a8\u6539\u5199\u5185\u5bb9\uff0c\u7cfb\u7edf\u53ea\u505a\u63d0\u9192\u3002",
  automatic: "\u7cfb\u7edf\u5df2\u81ea\u52a8\u6267\u884c",
  noActualChange: "\u6ca1\u6709\u53ef\u6267\u884c\u7684\u81ea\u52a8\u4fee\u6539\u3002",
};

async function fetchJson(url, options) {
  const response = await fetch(url, options);
  if (!response.ok) throw new Error(await response.text());
  return response.json();
}

function App() {
  const [file, setFile] = useState(null);
  const [status, setStatus] = useState("idle");
  const [job, setJob] = useState(null);
  const [uploaded, setUploaded] = useState(null);
  const [revised, setRevised] = useState(null);
  const [originalPreview, setOriginalPreview] = useState(null);
  const [revisedPreview, setRevisedPreview] = useState(null);
  const [previewMode, setPreviewMode] = useState("original");
  const [error, setError] = useState("");

  async function analyze() {
    if (!file) return;
    setStatus("uploading");
    setError("");
    setJob(null);
    setUploaded(null);
    setRevised(null);
    setOriginalPreview(null);
    setRevisedPreview(null);
    try {
      const form = new FormData();
      form.append("file", file);
      const uploadedDoc = await fetchJson(`${API_BASE}/documents`, { method: "POST", body: form });
      setUploaded(uploadedDoc);
      setStatus("analyzing");
      const analysis = await fetchJson(`${API_BASE}/jobs/analyze/${uploadedDoc.document_id}`, { method: "POST" });
      const preview = await fetchJson(`${API_BASE}/documents/${uploadedDoc.document_id}/preview`);
      setJob(analysis);
      setOriginalPreview(preview);
      setPreviewMode("original");
      setStatus("done");
    } catch (err) {
      setError(err.message || String(err));
      setStatus("error");
    }
  }

  async function applyFixes() {
    if (!job) return;
    setStatus("applying");
    setError("");
    try {
      const payload = await fetchJson(`${API_BASE}/jobs/${job.job_id}/apply`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ issue_ids: job.result.issues.filter((item) => item.fixable).map((item) => item.id) }),
      });
      const preview = await fetchJson(`${API_BASE}/documents/${payload.revised_document_id}/preview`);
      setRevised(payload);
      setRevisedPreview(preview);
      setPreviewMode("revised");
      setStatus("done");
    } catch (err) {
      setError(err.message || String(err));
      setStatus("error");
    }
  }

  async function openDocument(documentId) {
    if (!documentId) return;
    setError("");
    try {
      await fetchJson(`${API_BASE}/documents/${documentId}/open`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({}),
      });
    } catch (err) {
      setError(err.message || String(err));
    }
  }

  async function openComparison() {
    if (!job || !revised) return;
    setError("");
    try {
      await fetchJson(`${API_BASE}/jobs/${job.job_id}/open-comparison`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({}),
      });
    } catch (err) {
      setError(err.message || String(err));
    }
  }

  const issues = job?.result?.issues || [];
  const fixableCount = issues.filter((item) => item.fixable).length;
  const changes = revised?.applied_changes || [];
  const activePreview = previewMode === "revised" ? revisedPreview : originalPreview;
  const originalDownload = uploaded ? `${API_BASE}/documents/${uploaded.document_id}/download` : null;
  const revisedDownload = revised ? `${API_BASE}/documents/${revised.revised_document_id}/download` : null;

  return (
    <main className="app">
      <aside className="sidebar">
        <div className="brand">
          <FileText size={24} />
          <div>
            <h1>{T.title}</h1>
            <p>{T.profile}</p>
          </div>
        </div>
        <label className="dropzone">
          <Upload size={28} />
          <span>{file ? file.name : T.choose}</span>
          <input type="file" accept=".docx" onChange={(event) => setFile(event.target.files?.[0] || null)} />
        </label>
        <section className="guide">
          <h2>{T.headingGuideTitle}</h2>
          <p>{T.headingGuide}</p>
        </section>
        <button className="primary" disabled={!file || ["uploading", "analyzing"].includes(status)} onClick={analyze}>
          {["uploading", "analyzing"].includes(status) ? <Loader2 className="spin" size={18} /> : <CheckCircle2 size={18} />}
          {T.analyze}
        </button>
        {job && (
          <button className="secondary" disabled={!fixableCount || status === "applying"} onClick={applyFixes}>
            {status === "applying" ? <Loader2 className="spin" size={18} /> : <CheckCircle2 size={18} />}
            {T.apply} {fixableCount}
          </button>
        )}
        {originalDownload && (
          <a className="download" href={originalDownload}>
            <Download size={17} />
            {T.downloadOriginal}
          </a>
        )}
        {uploaded && (
          <button className="outline" onClick={() => openDocument(uploaded.document_id)}>
            <ExternalLink size={17} />
            {T.openOriginal}
          </button>
        )}
        {revisedDownload && (
          <a className="download accent" href={revisedDownload}>
            <Download size={17} />
            {T.downloadRevised}
          </a>
        )}
        {revised && (
          <>
            <button className="outline" onClick={() => openDocument(revised.revised_document_id)}>
              <ExternalLink size={17} />
              {T.openRevised}
            </button>
            <button className="outline accentOutline" onClick={openComparison}>
              <ExternalLink size={17} />
              {T.openCompare}
            </button>
          </>
        )}
        {error && <p className="error">{error}</p>}
      </aside>

      <section className="content">
        <header className="summary">
          <div>
            <span>{T.result}</span>
            <strong>{issues.length}</strong>
          </div>
          <div>
            <span>{T.fixable}</span>
            <strong>{fixableCount}</strong>
          </div>
          <div>
            <span>{T.status}</span>
            <strong>{status}</strong>
          </div>
        </header>

        <section className="panel">
          <div className="panelHead">
            <h2>{T.changes}</h2>
          </div>
          {!revised && <p className="empty">{T.noChanges}</p>}
          {revised && changes.length === 0 && <p className="empty">{T.noActualChange}</p>}
          {changes.map((change, index) => (
            <article className="change" key={`${change.category}-${index}`}>
              <div className="issueHead">
                <span className="fixable">{change.category}</span>
                <span>{change.location}</span>
                {change.automatic && <span className="fixable">{T.automatic}</span>}
              </div>
              <h3>{change.description}</h3>
              {change.before && <p><b>Before:</b> {change.before}</p>}
              {change.after && <p><b>After:</b> {change.after}</p>}
            </article>
          ))}
        </section>

        <section className="panel">
          <div className="panelHead">
            <h2>{T.preview}</h2>
            <div className="tabs">
              <button className={previewMode === "original" ? "tab active" : "tab"} onClick={() => setPreviewMode("original")} disabled={!originalPreview}>
                {T.original}
              </button>
              <button className={previewMode === "revised" ? "tab active" : "tab"} onClick={() => setPreviewMode("revised")} disabled={!revisedPreview}>
                {T.revised}
              </button>
            </div>
          </div>
          {!activePreview && <p className="empty">{T.noDoc}</p>}
          {activePreview && (
            <div className="docPreview">
              {activePreview.paragraphs.map((paragraph) => (
                <p key={paragraph.index}>
                  <span>{paragraph.index}</span>
                  {paragraph.text}
                </p>
              ))}
            </div>
          )}
        </section>

        <section className="issueList">
          {issues.map((issue) => (
            <article className="issue" key={issue.id}>
              <div className="issueHead">
                <span className={`severity ${issue.severity}`}>{issue.severity}</span>
                <span>{issue.category}</span>
                {issue.fixable ? <span className="fixable">{T.canFix}</span> : <span className="manual">{T.manual}</span>}
              </div>
              <h2>{issue.message}</h2>
              <p>{issue.location}</p>
              {!issue.fixable && <p className="hint">{T.noAutoChange}</p>}
              <dl>
                <dt>{T.expected}</dt>
                <dd>{issue.expected}</dd>
                {issue.actual && (
                  <>
                    <dt>{T.actual}</dt>
                    <dd>{issue.actual}</dd>
                  </>
                )}
              </dl>
            </article>
          ))}
        </section>
      </section>
    </main>
  );
}

createRoot(document.getElementById("root")).render(<App />);
