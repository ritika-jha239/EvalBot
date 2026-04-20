import { useState, useRef, useCallback, useEffect } from "react";
import * as XLSX from "xlsx";

// FIX 1: Never use process.env for the key. Always read fresh from localStorage.
const KEY_STORE    = "evalbot_or_key";
const STORAGE_KEY  = "evalbot_approvals_v1";
const SESSION_KEY  = "evalbot_session_v1";

// CRITICAL: read key fresh on every API call — never cache at module load time
const getKey = () => (localStorage.getItem(KEY_STORE) || "").trim();

// ─────────────────────────────────────────────────────────────────────────────
// PERSISTENCE
// ─────────────────────────────────────────────────────────────────────────────
const loadApprovals = () => { try { return JSON.parse(localStorage.getItem(STORAGE_KEY) || "[]"); } catch { return []; } };
const saveApprovals = (l) => localStorage.setItem(STORAGE_KEY, JSON.stringify(l));
const loadSession   = () => { try { return JSON.parse(localStorage.getItem(SESSION_KEY) || "null"); } catch { return null; } };
const saveSession   = (d) => localStorage.setItem(SESSION_KEY, JSON.stringify(d));

// ─────────────────────────────────────────────────────────────────────────────
// FILE READING — PDF / DOCX / plain text
// ─────────────────────────────────────────────────────────────────────────────
function readAsArrayBuffer(file) {
  return new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = rej; r.readAsArrayBuffer(file); });
}
function readAsText(file) {
  return new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = rej; r.readAsText(file); });
}

async function extractPdfText(file) {
  return new Promise((resolve) => {
    const reader = new FileReader();
    reader.onload = async () => {
      try {
        // Use pdf.js from unpkg which has correct CORS headers
        const pdfjsLib = await import(
          "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.4.120/pdf.min.js"
        ).catch(() => null);
        
        if (!pdfjsLib) {
          // Fallback: read raw bytes and extract visible ASCII text
          const bytes = new Uint8Array(reader.result);
          let text = "";
          for (let i = 0; i < bytes.length - 1; i++) {
            const c = bytes[i];
            if (c >= 32 && c < 127) text += String.fromCharCode(c);
            else if (c === 10 || c === 13) text += " ";
          }
          // Extract readable strings (length > 3)
          const readable = text.match(/[A-Za-z0-9@./: ,-]{4,}/g) || [];
          resolve(readable.join(" ").replace(/\s+/g, " ").trim());
          return;
        }

        pdfjsLib.GlobalWorkerOptions.workerSrc = "";
        const pdf = await pdfjsLib.getDocument({ data: reader.result }).promise;
        let result = "";
        for (let i = 1; i <= pdf.numPages; i++) {
          const page = await pdf.getPage(i);
          const content = await page.getTextContent();
          result += content.items.map(it => it.str).join(" ") + "\n";
        }
        resolve(result.trim());
      } catch (e) {
        // Raw text fallback
        const bytes = new Uint8Array(reader.result);
        let text = "";
        for (let i = 0; i < bytes.length; i++) {
          const c = bytes[i];
          if (c >= 32 && c < 127) text += String.fromCharCode(c);
          else if (c === 10) text += " ";
        }
        resolve(text.replace(/\s+/g, " ").trim());
      }
    };
    reader.readAsArrayBuffer(file);
  });
}

async function extractDocxText(file) {
  const mammoth = await import("mammoth/mammoth.browser");
  const ab = await readAsArrayBuffer(file);
  const result = await mammoth.extractRawText({ arrayBuffer: ab });
  return result.value.trim();
}

async function readAnyFile(file) {
  const ext = file.name.split(".").pop().toLowerCase();
  try {
    if (ext === "pdf")               return await extractPdfText(file);
    if (ext === "docx" || ext === "doc") return await extractDocxText(file);
    return await readAsText(file);
  } catch (e) {
    console.error(`Failed to read ${file.name}:`, e);
    return `[Could not parse file: ${e.message}]`;
  }
}

function collectFiles(fileList) {
  return Array.from(fileList).filter(
    (f) => f.size > 0 && /\.(txt|json|csv|md|pdf|doc|docx)$/i.test(f.name)
  );
}

// ─────────────────────────────────────────────────────────────────────────────
// SAFE JSON EXTRACTOR
// ─────────────────────────────────────────────────────────────────────────────
function safeParseJSON(raw) {
  if (!raw) return null;
  let s = raw.replace(/```json\s*/gi, "").replace(/```\s*/g, "").trim();
  try { return JSON.parse(s); } catch { /* fall through */ }
  const start = s.indexOf("{");
  const end   = s.lastIndexOf("}");
  if (start !== -1 && end !== -1) {
    try { return JSON.parse(s.slice(start, end + 1)); } catch { /* fall through */ }
  }
  return null;
}

// ─────────────────────────────────────────────────────────────────────────────
// FIX 1 APPLIED: callOR reads key fresh from localStorage every single call
// ─────────────────────────────────────────────────────────────────────────────
async function callOR({ model, system, user, maxTokens = 1500 }) {
  const key = getKey();                          // <-- fresh read every time
  if (!key) throw new Error("NO_KEY: no API key stored in localStorage");

  console.log(`[OR] model=${model} key=${key.slice(0, 14)}...`);

  const res = await fetch("https://openrouter.ai/api/v1/chat/completions", {
    method: "POST",
    headers: {
      "Content-Type":  "application/json",
      "Authorization": `Bearer ${key}`,
      "HTTP-Referer":  "http://localhost:3000",
      "X-Title":       "EvalBot",
    },
    body: JSON.stringify({
      model,
      max_tokens:  maxTokens,
      temperature: 0,
      messages: [
        { role: "system", content: system },
        { role: "user",   content: user   },
      ],
    }),
  });

  const data = await res.json().catch(() => ({}));
  console.log(`[OR] status=${res.status}`, data);

  if (res.status === 429) {
    throw new Error("Rate limited — wait 60 seconds then click Evaluate again.");
  }
  if (!res.ok || data.error) throw new Error(data?.error?.message || `HTTP ${res.status}`);
  const content = data.choices?.[0]?.message?.content;
  if (!content) throw new Error("Empty response from model");
  return content;
}

// ─────────────────────────────────────────────────────────────────────────────
// STAGE 1 — Extract student info (uses callOR which reads key fresh)
// ─────────────────────────────────────────────────────────────────────────────
async function extractStudentInfo(fileName, fileText) {
  const truncated = fileText.length > 6000 ? fileText.slice(0, 6000) + "\n...[truncated]" : fileText;

  const system = `You extract student assignment metadata from uploaded files.

Return ONLY a single valid JSON object — no markdown, no explanation, no extra text before or after.

JSON keys (all required, use empty string "" if not found):
- "name"                → Full student name
- "registration_number" → Student roll/reg number. Search ALL of these labels (case-insensitive): "Registration Number", "Registration No", "Reg No", "Reg. No", "Reg.No", "RegNo", "Roll No", "Roll Number", "Regd No", "Regd. No", "Student ID", "ID", "Enrollment No", "Enroll No", "Student No", "Reg", "Registration". Extract the alphanumeric value that follows ANY of these labels.
- "github"              → Full GitHub repo URL starting https://github.com/ — if present in any form.
- "remarks"             → 2-3 sentence summary of what the project does. Then on a new line write "Links:" and list ALL other URLs found (Vercel, Netlify, Drive, demo, screenshots etc), one per line prefixed "- ". Write "Links:\\n- none" if no other URLs found.
- "student_remarks"     → Any personal notes, self-assessment, or comments written by the student about their own project. Empty string if none.

Example: {"name":"Arun Kumar","registration_number":"22CS001","github":"https://github.com/arun/proj","remarks":"Weather app using React and OpenWeather API. Features 7-day forecast and search.\\nLinks:\\n- https://weather.vercel.app","student_remarks":"Mobile styling needs improvement."}`;

  const raw = await callOR({
    model:     "openai/gpt-4o-mini",
    system,
    user:      `File name: ${fileName}\n\nContent:\n${truncated}`,
    maxTokens: 1000,
  });

  console.log(`[GPT raw for ${fileName}]:`, raw);
  const parsed = safeParseJSON(raw);
  if (!parsed) throw new Error(`Unparseable response: ${raw.slice(0, 120)}`);

  return {
    name:                (parsed.name                || "").trim(),
    registration_number: (parsed.registration_number || "").trim(),
    github:              (parsed.github              || "").trim(),
    remarks:             (parsed.remarks             || "").trim(),
    student_remarks:     (parsed.student_remarks     || "").trim(),
    _raw:                raw,
  };
}

// ─────────────────────────────────────────────────────────────────────────────
// STAGE 2 — Claude evaluates a batch (uses callOR which reads key fresh)
// ─────────────────────────────────────────────────────────────────────────────
const SYSTEM_PROMPT_TEMPLATE = `You are a strict academic evaluator.
Evaluate student projects ONLY based on the RULES provided. DO NOT invent criteria.
RULES:
{{RULES_GO_HERE}}
-----
INPUT: JSON array of students — each has: name, registration_number, github, remarks.
For each student, read their github and remarks field and assign real marks for EACH rule criterion. Do NOT return zeros. Write a real summary explaining why you gave those marks.

Return ONLY this JSON, no other text:
{"results":[{"name":"STUDENT_NAME","registration_number":"REG_NO","scores":{"breakdown":{"CRITERION_NAME":MARKS_NUMBER},"total":TOTAL_NUMBER},"summary":"YOUR_JUSTIFICATION"}]}`;


async function evaluateBatch(rules, batch) {
  const system = SYSTEM_PROMPT_TEMPLATE.replace("{{RULES_GO_HERE}}", rules);
  const raw = await callOR({
    model:      "openai/gpt-4o-mini",
    system,
    user:      `Evaluate and return ONLY JSON:\n${JSON.stringify(batch, null, 2)}`,
    maxTokens: 4000,
  });
  console.log("[Claude raw]:", raw);
  const parsed = safeParseJSON(raw);
  if (!parsed?.results) throw new Error("Claude returned unparseable JSON");
  return parsed.results;
}

// ─────────────────────────────────────────────────────────────────────────────
// STUDENT CARD
// ─────────────────────────────────────────────────────────────────────────────
function StudentCard({ student, approvalRecord, onApprove, isProblem }) {
  const [open, setOpen]         = useState(false);
  const [editing, setEditing]   = useState(false);
  const [showRaw, setShowRaw]   = useState(false);
  const [editMarks, setEditMarks] = useState(approvalRecord?.profMarks ?? student.scores?.total ?? "");
  const [editRemark, setEditRemark] = useState(approvalRecord?.profRemark ?? "");

  useEffect(() => {
    if (approvalRecord) {
      setEditMarks(approvalRecord.profMarks ?? "");
      setEditRemark(approvalRecord.profRemark ?? "");
    }
  }, [approvalRecord]);

  const isApproved = !!approvalRecord;
  const aiScore    = student.scores?.total ?? null;
  const accent     = isProblem ? "#f59e0b" : isApproved ? "#16a34a" : "#6366f1";

  const handleSave = () => {
    onApprove({
      id:                  student.id,
      name:                student.name,
      registration_number: student.registration_number,
      github:              student.github,
      claudeSummary:       student.summary          || "",
      studentRemarks:      student.student_remarks  || "",
      aiMarks:             aiScore,
      profMarks:           Number(editMarks),
      profRemark:          editRemark,
      approvedAt:          approvalRecord?.approvedAt || new Date().toISOString(),
      updatedAt:           new Date().toISOString(),
    });
    setEditing(false);
  };

  const remarksText = student.remarks || "";
  const urlRegex    = /https?:\/\/[^\s,)>\]"'\n]+/g;
  const linkSplit   = remarksText.split(/links?:/i);
  const descText    = linkSplit[0].replace(/project description:?/i, "").trim();
  const linksBlock  = linkSplit[1] || "";
  const allLinks    = [...new Set(linksBlock.match(urlRegex) || [])];
  const nonGhLinks  = allLinks.filter(l => !l.includes("github.com"));
  const mainGithub  = student.github || "";

  const missing = [
    !student.name                && "name",
    !student.registration_number && "reg no",
    !student.github              && "GitHub",
  ].filter(Boolean);

  return (
    <div style={{ background: "#fff", border: `1.5px solid ${open ? accent : "#e2e8f0"}`, borderRadius: 14, overflow: "hidden", boxShadow: open ? `0 4px 20px ${accent}18` : "0 1px 4px #0000000a", transition: "all 0.18s" }}>

      {/* HEADER */}
      <div onClick={() => setOpen(p => !p)} style={{ display: "flex", alignItems: "center", gap: 10, padding: "13px 16px", cursor: "pointer", userSelect: "none", background: open ? `${accent}08` : "#fff" }}>
        <div style={{ width: 9, height: 9, borderRadius: "50%", background: accent, flexShrink: 0, boxShadow: `0 0 0 3px ${accent}22` }} />
        <div style={{ flex: 1, minWidth: 0 }}>
          <div style={{ fontWeight: 700, fontSize: 14, color: "#1e293b", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>
            {student.name || <em style={{ color: "#94a3b8", fontStyle: "normal" }}>No name found</em>}
          </div>
          <div style={{ fontSize: 11.5, color: student.registration_number ? "#64748b" : "#f59e0b", marginTop: 1 }}>
            {student.registration_number || "⚠ No registration number"}{student._file ? ` · ${student._file}` : ""}
          </div>
        </div>
        <div style={{ display: "flex", alignItems: "center", gap: 7, flexShrink: 0 }}>
          {aiScore !== null && <Chip bg="#ede9fe" color="#6366f1" border="#c4b5fd">AI {aiScore}</Chip>}
          {isApproved         && <Chip bg="#dcfce7" color="#16a34a" border="#bbf7d0">✓ {approvalRecord.profMarks}pts</Chip>}
          {isProblem          && <Chip bg="#fef3c7" color="#d97706" border="#fde68a">⚠ Incomplete</Chip>}
          <span style={{ color: "#94a3b8", fontSize: 15 }}>{open ? "▲" : "▼"}</span>
        </div>
      </div>

      {/* BODY */}
      {open && (
        <div style={{ padding: "0 16px 16px", borderTop: "1px solid #f1f5f9", display: "flex", flexDirection: "column", gap: 12 }}>

          {missing.length > 0 && (
            <div style={{ background: "#fffbeb", border: "1px solid #fde68a", borderRadius: 8, padding: "8px 12px", fontSize: 12, color: "#92400e", marginTop: 12 }}>
              ⚠ Missing: <strong>{missing.join(", ")}</strong> — GPT could not find these in the file.
            </div>
          )}

          {/* Links */}
          <div style={{ display: "flex", gap: 8, marginTop: missing.length ? 0 : 12, flexWrap: "wrap" }}>
            {mainGithub
              ? <a href={mainGithub} target="_blank" rel="noreferrer" style={pill("#6366f1")}>⑂ GitHub</a>
              : <span style={{ ...pill("#94a3b8"), opacity: 0.45, cursor: "default" }}>⑂ No GitHub</span>}
            {nonGhLinks.map((l, i) => (
              <a key={i} href={l} target="_blank" rel="noreferrer" style={pill("#0891b2")}>
                🔗 {l.includes("vercel") ? "Vercel" : l.includes("netlify") ? "Netlify" : l.includes("drive") ? "Drive" : `Link ${i + 1}`}
              </a>
            ))}
          </div>

          {/* Project description */}
          {descText && (
            <Section label="Project Description">
              <div style={{ background: "#f8fafc", border: "1px solid #e2e8f0", borderRadius: 8, padding: "9px 12px", fontSize: 12.5, color: "#475569", lineHeight: 1.65 }}>
                {descText}
              </div>
            </Section>
          )}

          {/* Student's own remarks */}
          {student.student_remarks && (
            <Section label="Student's Own Remarks">
              <div style={{ background: "#fffbeb", border: "1px solid #fde68a", borderRadius: 8, padding: "9px 12px", fontSize: 12.5, color: "#78350f", lineHeight: 1.65 }}>
                {student.student_remarks}
              </div>
            </Section>
          )}

          {/* Score breakdown */}
          {student.scores?.breakdown && (
            <Section label="Score Breakdown">
              <div style={{ display: "flex", flexWrap: "wrap", gap: 6 }}>
                {Object.entries(student.scores.breakdown).map(([k, v]) => (
                  <div key={k} style={{ display: "flex", gap: 5, background: "#f1f5f9", border: "1px solid #e2e8f0", borderRadius: 7, padding: "3px 9px", fontSize: 11.5 }}>
                    <span style={{ color: "#64748b" }}>{k}</span>
                    <span style={{ color: "#6366f1", fontWeight: 700 }}>{v}</span>
                  </div>
                ))}
              </div>
            </Section>
          )}

          {/* Claude summary */}
          {student.summary && (
            <Section label="Claude Evaluation">
              <div style={{ background: "#f0f9ff", border: "1px solid #bae6fd", borderRadius: 8, padding: "9px 12px", fontSize: 12.5, color: "#0c4a6e", lineHeight: 1.65 }}>
                {student.summary}
              </div>
            </Section>
          )}

          {/* Marks + Approve */}
          <div style={{ background: "#fafafa", border: "1px solid #e2e8f0", borderRadius: 10, padding: "12px 14px", display: "flex", flexDirection: "column", gap: 10 }}>

            <div style={{ display: "flex", alignItems: "flex-end", gap: 14, flexWrap: "wrap" }}>
              <div>
                <div style={sl}>AI Suggested</div>
                <div style={{ background: "#ede9fe", color: "#6366f1", border: "1px solid #c4b5fd", borderRadius: 8, padding: "6px 18px", fontWeight: 800, fontSize: 22, textAlign: "center", minWidth: 64 }}>
                  {aiScore ?? "—"}
                </div>
              </div>
              <div style={{ color: "#cbd5e1", fontSize: 22, paddingBottom: 6 }}>→</div>
              <div>
                <div style={sl}>Final Marks {(!isApproved || editing) ? "(editable)" : ""}</div>
                <input
                  type="number"
                  value={editMarks}
                  onChange={e => setEditMarks(e.target.value)}
                  disabled={isApproved && !editing}
                  style={{ width: 90, background: isApproved && !editing ? "#f1f5f9" : "#fff", border: `1.5px solid ${isApproved && !editing ? "#e2e8f0" : "#6366f1"}`, borderRadius: 8, color: "#1e293b", padding: "6px 10px", fontSize: 22, fontWeight: 800, textAlign: "center" }}
                />
              </div>
            </div>

            <div>
              <div style={sl}>Professor's Remark</div>
              <textarea
                value={editRemark}
                onChange={e => setEditRemark(e.target.value)}
                disabled={isApproved && !editing}
                rows={2}
                placeholder="Add remark…"
                style={{ width: "100%", marginTop: 3, background: isApproved && !editing ? "#f8fafc" : "#fff", border: `1px solid ${isApproved && !editing ? "#e2e8f0" : "#cbd5e1"}`, borderRadius: 7, color: "#374151", padding: "7px 10px", fontSize: 12.5, resize: "vertical", boxSizing: "border-box", fontFamily: "inherit" }}
              />
            </div>

            <div style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" }}>
              {(!isApproved || editing)
                ? <button onClick={handleSave} style={actionBtn("#16a34a")}>{isApproved ? "💾 Save Changes" : "✓ Approve & Save"}</button>
                : <button onClick={() => { setEditing(true); setOpen(true); }} style={actionBtn("#6366f1")}>✏️ Edit</button>
              }
              {editing && <button onClick={() => setEditing(false)} style={actionBtn("#94a3b8")}>Cancel</button>}
              {isApproved && !editing && (
                <span style={{ fontSize: 11, color: "#94a3b8" }}>
                  Approved {new Date(approvalRecord.approvedAt).toLocaleDateString()}
                  {approvalRecord.updatedAt !== approvalRecord.approvedAt && " · edited"}
                </span>
              )}
            </div>
          </div>

          <div>
            <button onClick={() => setShowRaw(p => !p)} style={{ background: "none", border: "none", color: "#94a3b8", fontSize: 11, cursor: "pointer", padding: 0 }}>
              {showRaw ? "▲ Hide" : "▼ Show"} raw GPT output
            </button>
            {showRaw && (
              <pre style={{ background: "#f8fafc", border: "1px solid #e2e8f0", borderRadius: 7, padding: "8px 10px", fontSize: 10.5, color: "#475569", overflowX: "auto", whiteSpace: "pre-wrap", marginTop: 4 }}>
                {student._raw || "(not available)"}
              </pre>
            )}
          </div>
        </div>
      )}
    </div>
  );
}

const Chip = ({ bg, color, border, children }) => (
  <span style={{ background: bg, color, border: `1px solid ${border}`, borderRadius: 20, padding: "2px 9px", fontWeight: 700, fontSize: 11 }}>{children}</span>
);
const Section = ({ label, children }) => (
  <div><div style={sl}>{label}</div><div style={{ marginTop: 4 }}>{children}</div></div>
);
const pill      = (color) => ({ display: "inline-flex", alignItems: "center", gap: 4, padding: "3px 11px", borderRadius: 20, fontSize: 11.5, fontWeight: 600, color, background: color + "14", border: `1px solid ${color}33`, textDecoration: "none" });
const sl        = { fontSize: 10.5, fontWeight: 700, color: "#94a3b8", letterSpacing: 0.8, textTransform: "uppercase", marginBottom: 2 };
const actionBtn = (color) => ({ background: color, color: "#fff", border: "none", borderRadius: 8, padding: "8px 18px", fontWeight: 700, fontSize: 13, cursor: "pointer" });

// ─────────────────────────────────────────────────────────────────────────────
// MAIN APP
// ─────────────────────────────────────────────────────────────────────────────
export default function App() {
  // FIX 1: apiKey state + keySaved for the UI input panel
  const [apiKey,    setApiKey]    = useState(() => localStorage.getItem(KEY_STORE) || "");
  const [keyVisible, setKeyVisible] = useState(false);
  const [keySaved,  setKeySaved]  = useState(() => !!(localStorage.getItem(KEY_STORE) || "").trim());

  const [rules, setRules]             = useState("");
  const [uploadedFiles, setUploadedFiles] = useState([]);
  const [goodStudents, setGoodStudents]   = useState([]);
  const [probStudents, setProbStudents]   = useState([]);
  const [approvals, setApprovals]     = useState(loadApprovals);
  const [phase, setPhase]             = useState("idle");
  const [extractProg, setExtractProg] = useState({ done: 0, total: 0 });
  const [evalProg, setEvalProg]       = useState({ done: 0, total: 0 });
  const [logs, setLogs]               = useState([]);
  const [errors, setErrors]           = useState([]);
  const [view, setView]               = useState("good");

  const fileInputRef   = useRef();
  const folderInputRef = useRef();
  const goodRef        = useRef(null);
  const probRef        = useRef(null);

  const log  = (msg) => setLogs(p  => [...p, { type: "info",  msg }]);
  const warn = (msg) => setErrors(p => [...p, { type: "error", msg }]);

  useEffect(() => {
    const s = loadSession();
    if (s) {
      setGoodStudents(s.good || []);
      setProbStudents(s.prob || []);
      if ((s.good || []).length || (s.prob || []).length) {
        setPhase("done");
        setLogs([{ type: "info", msg: `💾 Restored session: ${(s.good||[]).length} students, ${(s.prob||[]).length} problems.` }]);
      }
    }
  }, []);

  // FIX 1: Save key to localStorage on button click
  const handleSaveKey = () => {
    const t = apiKey.trim();
    if (!t) { alert("Please enter your OpenRouter API key (sk-or-v1-...)."); return; }
    localStorage.setItem(KEY_STORE, t);
    setKeySaved(true);
    log(`🔑 API key saved! Prefix: ${t.slice(0, 14)}…`);
  };

  const handleFileInput = (fileList) => {
    const files = collectFiles(fileList);
    if (!files.length) { alert("No supported files found (.pdf .doc .docx .txt .json .csv .md)"); return; }
    setUploadedFiles(files);
    setLogs([{ type: "info", msg: `📂 ${files.length} file(s) ready.` }]);
    
  };

  const handleDrop = (e) => { e.preventDefault(); handleFileInput(e.dataTransfer.files); };

  // FIX 2: Clear All — wipes both localStorage keys and all state
  const clearAll = () => {
    if (!window.confirm("⚠️ Delete ALL evaluation data and approvals?\n\nThis cannot be undone.")) return;
    localStorage.removeItem(STORAGE_KEY);
    localStorage.removeItem(SESSION_KEY);
    setApprovals([]);
    setGoodStudents([]);
    setProbStudents([]);
    setUploadedFiles([]);
    setLogs([]);
    setErrors([]);
    setPhase("idle");
    setRules("");
    setExtractProg({ done: 0, total: 0 });
    setEvalProg({ done: 0, total: 0 });
    setLogs([{ type: "info", msg: "🗑️ All data cleared." }]);
  };

  // ── PIPELINE ──────────────────────────────────────────────────────────────
  const runPipeline = useCallback(async () => {
    const key = getKey();
    if (!key)               { alert("Enter and save your OpenRouter API key first."); return; }
    if (!uploadedFiles.length) { alert("Upload student files first."); return; }
    if (!rules.trim())         { alert("Enter evaluation rules first."); return; }

    setLogs([]); setErrors([]);
    setGoodStudents([]); setProbStudents([]);

    setPhase("extracting");
    setExtractProg({ done: 0, total: uploadedFiles.length });
    log(`📄 Stage 1: Extracting from ${uploadedFiles.length} file(s)… key: ${key.slice(0,14)}…`);

    const extracted = [];

    for (let i = 0; i < uploadedFiles.length; i++) {
      const file = uploadedFiles[i];
      log(`  → Reading: ${file.name}`);
      try {
        const text = await readAnyFile(file);
        if (!text || text.trim().length < 10) {
          warn(`  ✗ ${file.name}: empty or unreadable`);
          extracted.push({ id: crypto.randomUUID(), name: "", registration_number: "", github: "", remarks: "", student_remarks: "", _file: file.name, _raw: "", _error: "empty" });
        } else {
          const info = await extractStudentInfo(file.name, text);
          extracted.push({ id: crypto.randomUUID(), ...info, _file: file.name });
          log(`  ✓ ${file.name} | name:${info.name||"✗"} reg:${info.registration_number||"✗"} gh:${info.github?"✓":"✗"}`);
        }
      } catch (err) {
        warn(`  ✗ ${file.name}: ${err.message}`);
        extracted.push({ id: crypto.randomUUID(), name: "", registration_number: "", github: "", remarks: "", student_remarks: "", _file: file.name, _raw: "", _error: err.message });
      }
      setExtractProg({ done: i + 1, total: uploadedFiles.length });
    }

    const good = extracted.filter(s => s.name && s.registration_number);
    const prob = extracted.filter(s => !s.name || !s.registration_number);
    log(`\n✅ Extraction done: ${good.length} complete, ${prob.length} with issues.`);
    setProbStudents(prob);

    if (good.length === 0) {
      setPhase("done");
      warn("⚠ No students with name + registration number found. Check files.");
      saveSession({ good: [], prob });
      return;
    }

    setPhase("evaluating");
    log(`\n🤖 Stage 2: Evaluating ${good.length} students in batches of 5…`);
    const BATCH = 1; 
    setEvalProg({ done: 0, total: good.length });
    const evaluatedGood = [];

    for (let i = 0; i < good.length; i += BATCH) {
      const batch    = good.slice(i, i + BATCH);
      const batchNum = Math.floor(i / BATCH) + 1;
      log(`  → Batch ${batchNum}: students ${i + 1}–${Math.min(i + BATCH, good.length)}`);
      try {
        const payload = batch.map(({ id, name, registration_number, github, remarks }) =>
          ({ id, name, registration_number, github, remarks })
        );
        const results = await evaluateBatch(rules, payload);
        batch.forEach(s => {
          const r = results.find(x =>
            x.registration_number === s.registration_number ||
            x.name?.toLowerCase() === s.name?.toLowerCase()
          );
          evaluatedGood.push({ ...s, scores: r?.scores || null, summary: r?.summary || "" });
        });
        log(`  ✓ Batch ${batchNum} complete.`);
      } catch (err) {
        warn(`  ✗ Batch ${batchNum} failed: ${err.message}`);
        batch.forEach(s => evaluatedGood.push({ ...s, scores: null, summary: `Eval failed: ${err.message}` }));
      }
      setGoodStudents([...evaluatedGood]);
      setEvalProg({ done: Math.min(i + BATCH, good.length), total: good.length });
      if (i + BATCH < good.length) await new Promise(r => setTimeout(r, 35000));
    }

    saveSession({ good: evaluatedGood, prob });
    setPhase("done");
    log(`\n🎉 Done! ${evaluatedGood.length} evaluated. Approve and export when ready.`);
    setView("good");
  }, [uploadedFiles, rules]);

  const handleApprove = useCallback((record) => {
    setApprovals(prev => {
      const idx  = prev.findIndex(a => a.id === record.id);
      const next = idx !== -1 ? prev.map((a, i) => i === idx ? record : a) : [...prev, record];
      saveApprovals(next);
      return next;
    });
  }, []);

  const approveAll = () => {
    if (!window.confirm(`Approve all ${goodStudents.length} students with AI-suggested marks?`)) return;
    const now = new Date().toISOString();
    const records = goodStudents.map(s => ({
      id: s.id, name: s.name, registration_number: s.registration_number,
      github: s.github, claudeSummary: s.summary || "", studentRemarks: s.student_remarks || "",
      aiMarks: s.scores?.total ?? null, profMarks: s.scores?.total ?? 0, profRemark: "",
      approvedAt: now, updatedAt: now,
    }));
    setApprovals(prev => {
      const merged = [...prev];
      records.forEach(rec => {
        const idx = merged.findIndex(a => a.id === rec.id);
        if (idx !== -1) merged[idx] = rec; else merged.push(rec);
      });
      saveApprovals(merged);
      return merged;
    });
  };

  const downloadExcel = () => {
    if (!approvals.length) return alert("No approved students yet.");
    const rows = approvals.map(a => ({
      "Name":                   a.name,
      "Registration Number":    a.registration_number,
      "GitHub":                 a.github,
      "AI Score":               a.aiMarks ?? "",
      "Final Marks":            a.profMarks ?? "",
      "Professor Remark":       a.profRemark || "",
      "AI Evaluation Summary":  a.claudeSummary || "",
      "Student Remarks":        a.studentRemarks || "",
      "Approved At":            a.approvedAt ? new Date(a.approvedAt).toLocaleString() : "",
      "Last Updated":           a.updatedAt  ? new Date(a.updatedAt).toLocaleString()  : "",
    }));
    const ws = XLSX.utils.json_to_sheet(rows);
    ws["!cols"] = Object.keys(rows[0]).map(k => ({ wch: Math.max(k.length, ...rows.map(r => String(r[k] || "").length)) + 2 }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Evaluations");
    XLSX.writeFile(wb, "project_evaluations.xlsx");
  };

  const isRunning     = phase === "extracting" || phase === "evaluating";
  const approvedCount = approvals.length;
  const total         = goodStudents.length + probStudents.length;

  return (
    <div style={{ minHeight: "100vh", background: "#f1f5f9", color: "#1e293b", fontFamily: "'DM Mono','Fira Code',monospace" }}>

      {/* HEADER */}
      <header style={{ background: "#fff", borderBottom: "1px solid #e2e8f0", padding: "14px 28px", display: "flex", alignItems: "center", justifyContent: "space-between", position: "sticky", top: 0, zIndex: 20, boxShadow: "0 1px 6px #0000000d" }}>
        <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
          <div style={{ width: 36, height: 36, borderRadius: 10, background: "linear-gradient(135deg,#6366f1,#0891b2)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 18 }}>⚡</div>
          <div>
            <div style={{ fontWeight: 800, fontSize: 16, color: "#1e293b" }}>EvalBot</div>
            <div style={{ fontSize: 10.5, color: "#94a3b8" }}>GPT-4o Extract → Claude Grade</div>
          </div>
        </div>
        <div style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" }}>
          {total > 0 && <>
            <Badge label="Total"    value={total}              color="#6366f1" />
            <Badge label="Problems" value={probStudents.length} color="#f59e0b" />
            <Badge label="Approved" value={approvedCount}      color="#16a34a" />
          </>}
          <button onClick={downloadExcel}
            style={{ background: approvals.length ? "#16a34a" : "#f1f5f9", color: approvals.length ? "#fff" : "#94a3b8", border: "none", borderRadius: 9, padding: "8px 16px", fontWeight: 700, fontSize: 12.5, cursor: approvals.length ? "pointer" : "not-allowed" }}>
            ↓ Excel ({approvals.length})
          </button>
          {/* FIX 2: Clear All button */}
          <button onClick={clearAll}
            style={{ background: "#fff0f0", color: "#dc2626", border: "1.5px solid #fca5a5", borderRadius: 9, padding: "8px 14px", fontWeight: 700, fontSize: 12.5, cursor: "pointer" }}>
            🗑️ Clear All
          </button>
        </div>
      </header>

      <div style={{ maxWidth: 1240, margin: "0 auto", padding: "24px 20px" }}>

        {/* FIX 1: API KEY INPUT PANEL */}
        <div style={{ background: "#fff", border: `2px solid ${keySaved ? "#bbf7d0" : "#fca5a5"}`, borderRadius: 13, padding: "13px 16px", marginBottom: 18, display: "flex", alignItems: "flex-start", gap: 12, flexWrap: "wrap" }}>
          <span style={{ fontSize: 20, marginTop: 2 }}>{keySaved ? "🔑" : "⚠️"}</span>
          <div style={{ flex: 1, minWidth: 260 }}>
            <div style={{ fontWeight: 700, fontSize: 12, color: keySaved ? "#16a34a" : "#dc2626", marginBottom: 5 }}>
              {keySaved ? "OpenRouter API Key saved ✓" : "API Key required — enter your sk-or-v1-… key below"}
            </div>
            <div style={{ display: "flex", gap: 6 }}>
              <input
                type={keyVisible ? "text" : "password"}
                value={apiKey}
                onChange={e => setApiKey(e.target.value)}
                onKeyDown={e => e.key === "Enter" && handleSaveKey()}
                placeholder="sk-or-v1-..."
                style={{ flex: 1, background: "#f8fafc", border: "1px solid #e2e8f0", borderRadius: 7, padding: "7px 10px", fontSize: 12.5, fontFamily: "monospace", color: "#1e293b", outline: "none" }}
              />
              <button onClick={() => setKeyVisible(p => !p)}
                style={{ background: "#f1f5f9", border: "1px solid #e2e8f0", borderRadius: 7, padding: "7px 11px", fontSize: 12, cursor: "pointer", color: "#64748b" }}>
                {keyVisible ? "Hide" : "Show"}
              </button>
              <button onClick={handleSaveKey}
                style={{ background: "#6366f1", color: "#fff", border: "none", borderRadius: 7, padding: "7px 15px", fontSize: 12.5, fontWeight: 700, cursor: "pointer" }}>
                Save Key
              </button>
            </div>
          </div>
          <div style={{ fontSize: 11, color: "#94a3b8", lineHeight: 1.7 }}>
            Get key at <a href="https://openrouter.ai/keys" target="_blank" rel="noreferrer" style={{ color: "#6366f1" }}>openrouter.ai/keys</a>
            <br />Stored in your browser only.
          </div>
        </div>

        {/* INPUT ROW */}
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 18, marginBottom: 20 }}>

          <PanelCard title="📋 Evaluation Rules">
            <textarea value={rules} onChange={e => setRules(e.target.value)} rows={9}
              placeholder={"e.g.\n- Deployed on Vercel: 20 marks\n- GitHub with commits: 20 marks\n- Responsive UI: 15 marks\n- Code quality: 25 marks\n- README present: 10 marks\n- Creative design: 10 marks"}
              style={taStyle} />
          </PanelCard>

          <PanelCard title="📁 Student Files">
            <div
              onDrop={handleDrop} onDragOver={e => e.preventDefault()}
              style={{ border: `2px dashed ${uploadedFiles.length ? "#6366f1" : "#cbd5e1"}`, borderRadius: 10, padding: "20px 16px", textAlign: "center", marginBottom: 12, background: uploadedFiles.length ? "#f5f3ff" : "#fafafa", transition: "all 0.2s" }}>
              <div style={{ fontSize: 28, marginBottom: 6 }}>📂</div>
              <div style={{ fontWeight: 600, color: "#475569", fontSize: 13, marginBottom: 3 }}>
                {uploadedFiles.length ? `${uploadedFiles.length} file(s) selected` : "Drag & drop files or folder here"}
              </div>
              <div style={{ fontSize: 11, color: "#94a3b8", marginBottom: 10 }}>PDF · DOC · DOCX · TXT · JSON · CSV · MD</div>
              <div style={{ display: "flex", gap: 8, justifyContent: "center" }}>
                <button onClick={() => fileInputRef.current?.click()} style={outlineBtn("#6366f1")}>📄 Files</button>
                <button onClick={() => folderInputRef.current?.click()} style={outlineBtn("#0891b2")}>📁 Folder</button>
              </div>
              <input ref={fileInputRef} type="file" multiple accept=".txt,.json,.csv,.md,.pdf,.doc,.docx" style={{ display: "none" }} onChange={e => handleFileInput(e.target.files)} />
              {/* eslint-disable-next-line */}
              <input ref={folderInputRef} type="file" multiple webkitdirectory="" directory="" style={{ display: "none" }} onChange={e => handleFileInput(e.target.files)} />
            </div>
            {uploadedFiles.length > 0 && (
              <div style={{ maxHeight: 110, overflowY: "auto", display: "flex", flexDirection: "column", gap: 3 }}>
                {uploadedFiles.map((f, i) => (
                  <div key={i} style={{ fontSize: 11.5, color: "#64748b", display: "flex", gap: 8 }}>
                    <span style={{ color: "#6366f1" }}>▸</span>
                    <span style={{ flex: 1, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{f.name}</span>
                    <span style={{ color: "#cbd5e1" }}>{(f.size / 1024).toFixed(1)}KB</span>
                  </div>
                ))}
              </div>
            )}
          </PanelCard>
        </div>

        {/* RUN BUTTON */}
        <div style={{ textAlign: "center", marginBottom: 22 }}>
          <button onClick={runPipeline} disabled={isRunning}
            style={{ background: isRunning ? "#e2e8f0" : "linear-gradient(135deg,#6366f1,#0891b2)", color: isRunning ? "#94a3b8" : "#fff", border: "none", borderRadius: 12, padding: "13px 40px", fontSize: 15, fontWeight: 800, cursor: isRunning ? "not-allowed" : "pointer", boxShadow: !isRunning ? "0 4px 20px #6366f133" : "none", transition: "all 0.2s" }}>
            {isRunning ? "⏳ Running…" : "🚀 Extract & Evaluate"}
          </button>
          {phase !== "idle" && (
            <div style={{ maxWidth: 520, margin: "14px auto 0", display: "flex", flexDirection: "column", gap: 8 }}>
              <PBar label="Stage 1 — GPT Extraction"   done={extractProg.done} total={extractProg.total || uploadedFiles.length} color="#f59e0b" />
              <PBar label="Stage 2 — Claude Evaluation" done={evalProg.done}    total={evalProg.total || 1}                        color="#6366f1" />
            </div>
          )}
          {phase === "done" && <div style={{ marginTop: 10, fontSize: 12.5, color: "#16a34a", fontWeight: 600 }}>🎉 Pipeline complete!</div>}
        </div>

        {/* LOG PANEL */}
        {(logs.length > 0 || errors.length > 0) && (
          <div style={{ background: "#fff", border: "1px solid #e2e8f0", borderRadius: 10, padding: "12px 16px", marginBottom: 20, maxHeight: 200, overflowY: "auto", boxShadow: "0 1px 4px #0000000a" }}>
            <div style={{ fontSize: 10, fontWeight: 700, color: "#94a3b8", letterSpacing: 1, textTransform: "uppercase", marginBottom: 6 }}>Pipeline Log</div>
            {logs.map((l, i)   => <div key={"l" + i} style={{ fontSize: 11.5, color: l.msg.includes("✓") ? "#16a34a" : l.msg.includes("→") ? "#475569" : "#1e293b", lineHeight: 1.85, whiteSpace: "pre-wrap" }}>{l.msg}</div>)}
            {errors.map((e, i) => <div key={"e" + i} style={{ fontSize: 11.5, color: "#ef4444", lineHeight: 1.85, whiteSpace: "pre-wrap" }}>{e.msg}</div>)}
          </div>
        )}

        {/* NAV BUTTONS */}
        {(goodStudents.length > 0 || probStudents.length > 0) && (
          <div style={{ display: "flex", gap: 10, marginBottom: 20, alignItems: "center", flexWrap: "wrap" }}>
            <button onClick={() => { setView("good"); goodRef.current?.scrollIntoView({ behavior: "smooth" }); }}
              style={{ ...navBtn, background: view === "good" ? "#6366f1" : "#fff", color: view === "good" ? "#fff" : "#6366f1", border: "1.5px solid #6366f1" }}>
              🎓 Students ({goodStudents.length})
            </button>
            <button onClick={() => { setView("problems"); probRef.current?.scrollIntoView({ behavior: "smooth" }); }}
              style={{ ...navBtn, background: view === "problems" ? "#f59e0b" : "#fff", color: view === "problems" ? "#fff" : "#d97706", border: "1.5px solid #f59e0b" }}>
              ⚠️ Problems ({probStudents.length})
            </button>
            {goodStudents.length > 0 && (
              <button onClick={approveAll}
                style={{ ...navBtn, background: "#dcfce7", color: "#16a34a", border: "1.5px solid #86efac", marginLeft: "auto" }}>
                ✓ Approve All ({goodStudents.length})
              </button>
            )}
          </div>
        )}

        {/* GOOD STUDENTS */}
        {goodStudents.length > 0 && view === "good" && (
          <div ref={goodRef}>
            <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 14 }}>
              <span style={{ fontWeight: 800, fontSize: 16 }}>🎓 Evaluated Students</span>
              <span style={{ fontSize: 12, color: "#64748b" }}>{goodStudents.length} · {approvedCount} approved</span>
            </div>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(360px, 1fr))", gap: 12 }}>
              {goodStudents.map(s => (
                <StudentCard key={s.id} student={s} approvalRecord={approvals.find(a => a.id === s.id)} onApprove={handleApprove} isProblem={false} />
              ))}
            </div>
          </div>
        )}

        {/* PROBLEM CARDS */}
        {probStudents.length > 0 && view === "problems" && (
          <div ref={probRef}>
            <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 10 }}>
              <span style={{ fontWeight: 800, fontSize: 16, color: "#d97706" }}>⚠️ Problem Files</span>
              <span style={{ fontSize: 12, color: "#64748b" }}>{probStudents.length} file(s)</span>
            </div>
            <div style={{ background: "#fffbeb", border: "1px solid #fde68a", borderRadius: 10, padding: "10px 14px", marginBottom: 14, fontSize: 12, color: "#92400e", lineHeight: 1.6 }}>
              GPT could not extract <strong>name</strong> or <strong>registration number</strong> from these files.
              Open each card → click "Show raw GPT output" to see exactly what was parsed.
              Fix the source files and re-upload.
            </div>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(360px, 1fr))", gap: 12 }}>
              {probStudents.map(s => (
                <StudentCard key={s.id} student={s} approvalRecord={approvals.find(a => a.id === s.id)} onApprove={handleApprove} isProblem={true} />
              ))}
            </div>
          </div>
        )}

        {/* EMPTY STATE */}
        {total === 0 && !isRunning && phase === "idle" && (
          <div style={{ textAlign: "center", color: "#94a3b8", marginTop: 56 }}>
            <div style={{ fontSize: 50, marginBottom: 14 }}>🎓</div>
            <div style={{ fontSize: 15, fontWeight: 700, color: "#475569", marginBottom: 8 }}>Upload student files & enter rules</div>
            <div style={{ fontSize: 12.5, lineHeight: 2, maxWidth: 440, margin: "0 auto" }}>
              1 → Save your OpenRouter API key above<br />
              2 → Upload files (PDF / DOCX / TXT) and set rules<br />
              3 → Click Extract &amp; Evaluate<br />
              4 → Review · Edit marks · Approve · Export Excel
            </div>
            {loadApprovals().length > 0 && (
              <div style={{ marginTop: 16, fontSize: 12, color: "#6366f1", fontWeight: 600 }}>
                💾 {loadApprovals().length} previously approved record(s) in storage
              </div>
            )}
          </div>
        )}
      </div>
    </div>
  );
}

function PanelCard({ title, children }) {
  return (
    <div style={{ background: "#fff", border: "1px solid #e2e8f0", borderRadius: 14, padding: 18, boxShadow: "0 1px 4px #0000000a" }}>
      <div style={{ fontWeight: 700, fontSize: 13, color: "#475569", marginBottom: 12 }}>{title}</div>
      {children}
    </div>
  );
}
function Badge({ label, value, color }) {
  return (
    <div style={{ background: color + "12", border: `1px solid ${color}33`, borderRadius: 18, padding: "4px 12px", fontSize: 12, color, fontWeight: 700, display: "flex", gap: 5, alignItems: "center" }}>
      <span style={{ color: "#94a3b8", fontWeight: 400 }}>{label}</span>{value}
    </div>
  );
}
function PBar({ label, done, total, color }) {
  const pct = total ? Math.round((done / total) * 100) : 0;
  return (
    <div>
      <div style={{ display: "flex", justifyContent: "space-between", fontSize: 10.5, color: "#64748b", marginBottom: 3 }}>
        <span>{label}</span><span>{done}/{total} ({pct}%)</span>
      </div>
      <div style={{ background: "#f1f5f9", borderRadius: 99, height: 5, overflow: "hidden" }}>
        <div style={{ height: "100%", background: color, borderRadius: 99, width: `${pct}%`, transition: "width 0.4s ease" }} />
      </div>
    </div>
  );
}

const taStyle    = { width: "100%", background: "#f8fafc", border: "1px solid #e2e8f0", borderRadius: 9, color: "#374151", padding: "10px 13px", fontSize: 12.5, resize: "vertical", lineHeight: 1.65, boxSizing: "border-box", fontFamily: "inherit" };
const navBtn     = { padding: "8px 18px", borderRadius: 9, fontWeight: 700, fontSize: 13, cursor: "pointer", transition: "all 0.15s" };
const outlineBtn = (color) => ({ background: "#fff", color, border: `1.5px solid ${color}`, borderRadius: 7, padding: "6px 14px", fontWeight: 600, fontSize: 12, cursor: "pointer" });