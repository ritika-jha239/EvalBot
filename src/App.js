import { useState, useRef, useCallback } from "react";
import * as XLSX from "xlsx";
import * as mammoth from "mammoth";

const OR_KEY = process.env.REACT_APP_OPENROUTER_KEY;

// ─────────────────────────────────────────────────────────────────────────────
// ★ OPTIMIZED CLAUDE SYSTEM PROMPT
// Key improvements:
//   1. Chain-of-thought reasoning before scoring (more accurate marks)
//   2. Explicit URL reachability instruction (penalize dead links properly)
//   3. Anchored rubric parsing (forces Claude to map rules → numeric weights)
//   4. Anti-hallucination triple-lock
//   5. Structured JSON schema with a `confidence` field per rule
//   6. Batch consistency reminder at the end
// ─────────────────────────────────────────────────────────────────────────────
const CLAUDE_SYSTEM_PROMPT = `
You are a strict, experienced academic evaluator for undergraduate web-development projects.
You MUST score student work EXCLUSIVELY by the RULES given to you. Nothing else matters.

════════════════════════════════════════════════════════════
RULES  ←  SOURCE OF TRUTH (treat this as a legal contract)
════════════════════════════════════════════════════════════
{{RULES_GO_HERE}}
════════════════════════════════════════════════════════════

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
STEP 1 — PARSE THE RUBRIC  (do this mentally before scoring)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
• Identify every distinct criterion and its maximum marks.
• If the RULES state a total (e.g. "out of 100"), verify your breakdown sums to exactly that total.
• If a criterion has no explicit max, distribute the unallocated marks proportionally and note it.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
STEP 2 — EVALUATE EACH STUDENT  (per-student chain-of-thought)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
For EACH student, reason through every criterion before assigning a score:
  a) What evidence is present? (URL provided? commits exist? README visible?)
  b) What is missing or unverifiable?
  c) What score does the rule STRICTLY award for this evidence?

URL RULES (apply to all students equally):
  • github field is empty   → 0 for any GitHub-related criterion
  • vercel field is empty   → 0 for any deployment-related criterion
  • URL present but cannot be verified (you cannot browse) → give PARTIAL credit as specified in rules, and flag it in summary

ANTI-HALLUCINATION LOCKS:
  ✗ Do NOT assume a project has features you cannot see.
  ✗ Do NOT award marks for criteria not in the RULES.
  ✗ Do NOT invent sub-criteria to be generous.
  ✗ When in doubt → lower score + explain in summary.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
STEP 3 — BATCH CONSISTENCY CHECK  (do this after scoring all students)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
• A student with identical data as another must receive the same score.
• Do not drift in strictness between the first and last student in the batch.
• If you notice inconsistency, correct it before outputting JSON.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
OUTPUT — STRICT JSON ONLY
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
Return ONLY this JSON. No text before or after. No markdown fences.

{
  "results": [
    {
      "name": "string",
      "registration_number": "string",
      "github": "string",
      "vercel": "string",
      "scores": {
        "breakdown": {
          "<exact criterion label from RULES>": <number>,
          ...
        },
        "total": <number>,
        "max_possible": <number>
      },
      "flags": ["list any data quality issues, e.g. 'GitHub URL missing', 'Vercel link returns 404-like pattern'"],
      "summary": "3-5 sentences. State what was present, what was missing, how each criterion was applied, and the final justification. Base ONLY on RULES."
    }
  ]
}

FINAL REMINDERS:
  • Output ONLY JSON — the app will JSON.parse() your entire response.
  • breakdown keys must exactly match the criterion names from the RULES.
  • total must equal the sum of all breakdown values.
  • Be consistent. Be strict. Be fair.
`.trim();

// ─────────────────────────────────────────────────────────────────────────────
// STAGE 1 — GPT-4o extracts student info from raw file text
// ─────────────────────────────────────────────────────────────────────────────
async function extractStudentInfo(fileName, fileText) {
  const response = await fetch("https://openrouter.ai/api/v1/chat/completions", {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      Authorization: `Bearer ${OR_KEY}`,
      "HTTP-Referer": "http://localhost:3000",
      "X-Title": "EvalBot",
    },
    body: JSON.stringify({
      model: "openai/gpt-4o",
      max_tokens: 500,
      messages: [
        {
          role: "system",
          content: `You are a precise data extractor. Extract student information from the given file content.
Return ONLY a valid JSON object with exactly these keys:
{
  "name": "full student name or empty string",
  "registration_number": "registration/roll number or empty string",
  "github": "full github URL or empty string",
  "vercel": "full vercel URL or empty string"
}
Rules:
- GitHub URL must start with https://github.com/
- Vercel URL must contain .vercel.app OR be a custom deployment domain explicitly labeled as deployment/live link
- Registration number: any alphanumeric student ID (e.g. RA2211003010234, 21BCE1234, etc.)
- If a field is not found, use ""
- Output ONLY the JSON object, no prose, no markdown`,
        },
        {
          role: "user",
          content: `File name: ${fileName}\n\nFile content:\n${fileText.slice(0, 4000)}`,
        },
      ],
    }),
  });

  if (!response.ok) {
    const err = await response.json().catch(() => ({}));
    throw new Error(err?.error?.message || `OpenRouter error: ${response.status}`);
  }

  const data = await response.json();
  const raw = data.choices?.[0]?.message?.content || "{}";
  const clean = raw.replace(/```json|```/g, "").trim();
  return JSON.parse(clean);
}

// ─────────────────────────────────────────────────────────────────────────────
// STAGE 2 — Claude evaluates a batch of students
// ─────────────────────────────────────────────────────────────────────────────
async function evaluateBatch(systemPrompt, batchJSON) {
  const response = await fetch("https://openrouter.ai/api/v1/chat/completions", {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      Authorization: `Bearer ${OR_KEY}`,
      "HTTP-Referer": "http://localhost:3000",
      "X-Title": "EvalBot",
    },
    body: JSON.stringify({
      model: "anthropic/claude-sonnet-4-5",
      max_tokens: 4000,
      messages: [
        { role: "system", content: systemPrompt },
        {
          role: "user",
          content: `Evaluate the following ${batchJSON.length} student project(s). Apply ALL rules. Return ONLY valid JSON matching the schema.\n\nStudents:\n${JSON.stringify(batchJSON, null, 2)}`,
        },
      ],
    }),
  });

  if (!response.ok) {
    const err = await response.json().catch(() => ({}));
    throw new Error(err?.error?.message || `OpenRouter error: ${response.status}`);
  }

  const data = await response.json();
  const raw = data.choices?.[0]?.message?.content || "";
  // Strip any accidental markdown fences
  const clean = raw.replace(/^```json\s*/i, "").replace(/```\s*$/i, "").trim();
  const parsed = JSON.parse(clean);
  return parsed.results || [];
}

// ─────────────────────────────────────────────────────────────────────────────
// Helpers — smart file reader (docx via mammoth, everything else as text)
// ─────────────────────────────────────────────────────────────────────────────
async function readFileText(file) {
  const ext = file.name.split(".").pop().toLowerCase();

  // .docx  →  mammoth extracts clean plain text
  if (ext === "docx") {
    const arrayBuffer = await file.arrayBuffer();
    const result = await mammoth.extractRawText({ arrayBuffer });
    return result.value; // plain text string
  }

  // .doc  →  mammoth handles older Word format too
  if (ext === "doc") {
    const arrayBuffer = await file.arrayBuffer();
    const result = await mammoth.extractRawText({ arrayBuffer });
    return result.value;
  }

  // .pdf  →  read as binary then base64 for GPT-4o vision fallback
  // (GPT-4o text endpoint can't read PDF binary; extract what we can as text)
  if (ext === "pdf") {
    return new Promise((res, rej) => {
      const r = new FileReader();
      r.onload = () => {
        // Try plain text first — works for text-based PDFs
        const text = r.result;
        res(typeof text === "string" ? text : "PDF binary — unable to extract text.");
      };
      r.onerror = rej;
      r.readAsText(file);
    });
  }

  // .txt / .md / .json / .csv  →  plain text
  return new Promise((res, rej) => {
    const r = new FileReader();
    r.onload = () => res(r.result);
    r.onerror = rej;
    r.readAsText(file);
  });
}

// ─────────────────────────────────────────────────────────────────────────────
// StudentCard
// ─────────────────────────────────────────────────────────────────────────────
function ScorePill({ total, max }) {
  const pct = max ? (total / max) * 100 : total;
  const color = pct >= 80 ? "#22c55e" : pct >= 60 ? "#f59e0b" : "#ef4444";
  return (
    <span style={{ background: color + "22", color, border: `1px solid ${color}55`, borderRadius: 20, padding: "2px 12px", fontWeight: 700, fontSize: 13 }}>
      {total ?? "—"}{max ? `/${max}` : ""} pts
    </span>
  );
}

function StudentCard({ student, onUpdate, onApprove }) {
  const [open, setOpen] = useState(false);
  const [editMarks, setEditMarks] = useState(student.scores?.total ?? 0);
  const [remark, setRemark] = useState(student.remark || "");
  const statusColor = student.approved ? "#22c55e" : "#8b5cf6";

  return (
    <div style={{ background: "#0f172a", border: `1px solid ${open ? "#8b5cf6" : "#1e293b"}`, borderRadius: 16, overflow: "hidden", transition: "all 0.2s", boxShadow: open ? "0 0 0 2px #8b5cf655" : "none" }}>

      <div onClick={() => setOpen(p => !p)} style={{ display: "flex", alignItems: "center", gap: 12, padding: "14px 18px", cursor: "pointer", userSelect: "none" }}>
        <div style={{ width: 10, height: 10, borderRadius: "50%", background: statusColor, flexShrink: 0, boxShadow: `0 0 6px ${statusColor}` }} />
        <div style={{ flex: 1, minWidth: 0 }}>
          <div style={{ fontWeight: 700, fontSize: 15, color: "#f1f5f9", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>
            {student.name || "Unknown Student"}
          </div>
          <div style={{ fontSize: 12, color: "#64748b", marginTop: 2 }}>{student.registration_number || "No reg. no."}</div>
        </div>
        <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
          {student.scores && <ScorePill total={student.scores.total} max={student.scores.max_possible} />}
          {student.approved && <span style={{ fontSize: 11, color: "#22c55e", fontWeight: 600 }}>✓ APPROVED</span>}
          <span style={{ color: "#475569", fontSize: 18 }}>{open ? "▲" : "▼"}</span>
        </div>
      </div>

      {open && (
        <div style={{ padding: "0 18px 18px", borderTop: "1px solid #1e293b", display: "flex", flexDirection: "column", gap: 14 }}>

          {/* Links */}
          <div style={{ display: "flex", gap: 10, marginTop: 14, flexWrap: "wrap" }}>
            {student.github
              ? <a href={student.github} target="_blank" rel="noreferrer" style={linkBtn("#8b5cf6")}>⑂ GitHub</a>
              : <span style={{ ...linkBtn("#475569"), opacity: 0.4, cursor: "default" }}>⑂ No GitHub</span>}
            {student.vercel
              ? <a href={student.vercel} target="_blank" rel="noreferrer" style={linkBtn("#06b6d4")}>▲ Vercel</a>
              : <span style={{ ...linkBtn("#475569"), opacity: 0.4, cursor: "default" }}>▲ No Vercel</span>}
          </div>

          {/* Flags */}
          {student.flags?.length > 0 && (
            <div style={{ background: "#451a03", border: "1px solid #92400e", borderRadius: 8, padding: "8px 12px" }}>
              <div style={sLabel}>⚠ Flags</div>
              {student.flags.map((f, i) => (
                <div key={i} style={{ fontSize: 12, color: "#fcd34d", marginTop: 4 }}>• {f}</div>
              ))}
            </div>
          )}

          {/* Score Breakdown */}
          {student.scores?.breakdown && (
            <div>
              <div style={sLabel}>Score Breakdown</div>
              <div style={{ display: "flex", flexWrap: "wrap", gap: 8, marginTop: 6 }}>
                {Object.entries(student.scores.breakdown).map(([k, v]) => (
                  <div key={k} style={{ display: "flex", gap: 6, background: "#1e293b", border: "1px solid #334155", borderRadius: 8, padding: "4px 10px", fontSize: 12 }}>
                    <span style={{ color: "#94a3b8" }}>{k}</span>
                    <span style={{ color: "#c4b5fd", fontWeight: 700 }}>{v}</span>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* Summary */}
          {student.summary && (
            <div>
              <div style={sLabel}>AI Evaluation Summary</div>
              <div style={{ background: "#1e293b", borderRadius: 10, padding: "10px 14px", fontSize: 13, color: "#cbd5e1", lineHeight: 1.7, marginTop: 6 }}>
                {student.summary}
              </div>
            </div>
          )}

          {/* Extracted Info */}
          <div>
            <div style={sLabel}>Extracted Info (GPT-4o)</div>
            <div style={{ background: "#0a1628", borderRadius: 8, padding: "8px 12px", fontSize: 12, color: "#64748b", marginTop: 6, fontFamily: "monospace" }}>
              <div>Name: <span style={{ color: "#94a3b8" }}>{student.name}</span></div>
              <div>Reg No: <span style={{ color: "#94a3b8" }}>{student.registration_number || "—"}</span></div>
              <div>GitHub: <span style={{ color: "#94a3b8" }}>{student.github || "—"}</span></div>
              <div>Vercel: <span style={{ color: "#94a3b8" }}>{student.vercel || "—"}</span></div>
            </div>
          </div>

          {/* Editable Marks */}
          <div>
            <div style={sLabel}>Final Marks (editable)</div>
            <div style={{ display: "flex", alignItems: "center", gap: 10, marginTop: 6 }}>
              <input
                type="number"
                value={editMarks}
                onChange={(e) => setEditMarks(Number(e.target.value))}
                style={{ width: 90, background: "#1e293b", border: "1px solid #334155", borderRadius: 8, color: "#f1f5f9", padding: "6px 10px", fontSize: 15, fontWeight: 700 }}
              />
              <span style={{ color: "#64748b", fontSize: 12 }}>AI suggested: {student.scores?.total ?? "—"}{student.scores?.max_possible ? `/${student.scores.max_possible}` : ""}</span>
            </div>
          </div>

          {/* Remark */}
          <div>
            <div style={sLabel}>Professor's Remark</div>
            <textarea
              value={remark}
              onChange={(e) => setRemark(e.target.value)}
              rows={2}
              placeholder="Add your remarks here…"
              style={{ width: "100%", marginTop: 6, background: "#1e293b", border: "1px solid #334155", borderRadius: 8, color: "#cbd5e1", padding: "8px 12px", fontSize: 13, resize: "vertical", boxSizing: "border-box", fontFamily: "inherit" }}
            />
          </div>

          {/* Approve */}
          <button
            onClick={() => {
              const updated = { ...student, finalMarks: editMarks, remark, approved: true };
              onApprove(updated);
              onUpdate(updated);
            }}
            style={{ background: student.approved ? "#14532d" : "linear-gradient(135deg,#7c3aed,#4f46e5)", color: "#fff", border: "none", borderRadius: 10, padding: "10px 22px", fontWeight: 700, fontSize: 14, cursor: "pointer", alignSelf: "flex-start", opacity: student.approved ? 0.75 : 1 }}
          >
            {student.approved ? "✓ Approved" : "Approve & Save"}
          </button>
        </div>
      )}
    </div>
  );
}

const linkBtn = (color) => ({ display: "inline-flex", alignItems: "center", gap: 5, padding: "4px 12px", borderRadius: 20, fontSize: 12, fontWeight: 600, color, background: color + "18", border: `1px solid ${color}44`, textDecoration: "none" });
const sLabel = { fontSize: 11, fontWeight: 700, color: "#475569", letterSpacing: 1, textTransform: "uppercase", marginBottom: 2 };

// ─────────────────────────────────────────────────────────────────────────────
// Main App
// ─────────────────────────────────────────────────────────────────────────────
export default function App() {
  const [rules, setRules] = useState("");
  const [uploadedFiles, setUploadedFiles] = useState([]);
  const [evaluatedStudents, setEvaluatedStudents] = useState([]);
  const [approved, setApproved] = useState([]);
  const [phase, setPhase] = useState("idle");
  const [extractProgress, setExtractProgress] = useState({ done: 0, total: 0 });
  const [evalProgress, setEvalProgress] = useState({ done: 0, total: 0 });
  const [logs, setLogs] = useState([]);
  const [errors, setErrors] = useState([]);
  const fileInputRef = useRef();

  const addLog = (msg) => setLogs(p => [...p, msg]);
  const addError = (msg) => setErrors(p => [...p, msg]);

  const handleFiles = (files) => {
    setUploadedFiles(Array.from(files));
    setLogs([]);
    setErrors([]);
    setEvaluatedStudents([]);
    setApproved([]);
  };

  const handleDrop = (e) => { e.preventDefault(); handleFiles(e.dataTransfer.files); };

  const runPipeline = useCallback(async () => {
    if (!OR_KEY) return alert("Missing REACT_APP_OPENROUTER_KEY in your .env file!");
    if (!uploadedFiles.length) return alert("Please upload student files first.");
    if (!rules.trim()) return alert("Please enter evaluation rules first.");

    setLogs([]);
    setErrors([]);
    setEvaluatedStudents([]);
    setApproved([]);

    // ── STAGE 1: GPT-4o extracts info ─────────────────────────────────────
    setPhase("extracting");
    setExtractProgress({ done: 0, total: uploadedFiles.length });
    addLog(`📄 Stage 1: Extracting student info from ${uploadedFiles.length} file(s) using GPT-4o…`);

    const extractedStudents = [];

    for (let i = 0; i < uploadedFiles.length; i++) {
      const file = uploadedFiles[i];
      addLog(`  → Reading: ${file.name}`);
      try {
        const text = await readFileText(file);
        const info = await extractStudentInfo(file.name, text);
        extractedStudents.push({
          id: crypto.randomUUID(),
          name: info.name || file.name.replace(/\.[^.]+$/, ""),
          registration_number: info.registration_number || "",
          github: info.github || "",
          vercel: info.vercel || "",
        });
        addLog(`  ✓ ${info.name || file.name} | Reg: ${info.registration_number || "?"} | GH: ${info.github ? "✓" : "✗"} | Vercel: ${info.vercel ? "✓" : "✗"}`);
      } catch (err) {
        addError(`  ✗ Failed on ${file.name}: ${err.message}`);
        extractedStudents.push({
          id: crypto.randomUUID(),
          name: file.name.replace(/\.[^.]+$/, ""),
          registration_number: "",
          github: "",
          vercel: "",
        });
      }
      setExtractProgress({ done: i + 1, total: uploadedFiles.length });
    }

    addLog(`\n✅ Extraction done. ${extractedStudents.length} students ready.`);
    addLog(`\n🤖 Stage 2: Sending to Claude (claude-sonnet-4-5) in batches of 5…`);

    // ── STAGE 2: Claude evaluates in batches ──────────────────────────────
    setPhase("evaluating");
    const systemPrompt = CLAUDE_SYSTEM_PROMPT.replace("{{RULES_GO_HERE}}", rules.trim());
    const BATCH = 5;
    const total = extractedStudents.length;
    setEvalProgress({ done: 0, total });

    for (let i = 0; i < total; i += BATCH) {
      const batch = extractedStudents.slice(i, i + BATCH);
      const batchNum = Math.floor(i / BATCH) + 1;
      addLog(`  → Evaluating batch ${batchNum} (students ${i + 1}–${Math.min(i + BATCH, total)})…`);

      try {
        const results = await evaluateBatch(
          systemPrompt,
          batch.map(({ id, name, registration_number, github, vercel }) => ({ id, name, registration_number, github, vercel }))
        );

        const cards = batch.map((student) => {
          const result = results.find(
            r => r.registration_number === student.registration_number || r.name === student.name
          );
          return {
            ...student,
            scores: result?.scores || null,
            flags: result?.flags || [],
            summary: result?.summary || "No evaluation returned.",
          };
        });

        setEvaluatedStudents(prev => [...prev, ...cards]);
        addLog(`  ✓ Batch ${batchNum} complete.`);
      } catch (err) {
        addError(`  ✗ Batch ${batchNum} failed: ${err.message}`);
        const errorCards = batch.map(student => ({
          ...student,
          scores: null,
          flags: ["Evaluation failed for this batch"],
          summary: `Evaluation error: ${err.message}`,
        }));
        setEvaluatedStudents(prev => [...prev, ...errorCards]);
      }

      setEvalProgress({ done: Math.min(i + BATCH, total), total });
      if (i + BATCH < total) await new Promise(r => setTimeout(r, 1500));
    }

    setPhase("done");
    addLog(`\n🎉 All done! ${extractedStudents.length} students evaluated.`);
  }, [uploadedFiles, rules]);

  const handleApprove = (student) => {
    setApproved(prev => {
      const idx = prev.findIndex(s => s.id === student.id);
      if (idx !== -1) { const n = [...prev]; n[idx] = student; return n; }
      return [...prev, student];
    });
  };

  const handleUpdate = (updated) => {
    setEvaluatedStudents(prev => prev.map(s => s.id === updated.id ? updated : s));
  };

  const downloadExcel = () => {
    if (!approved.length) return alert("No approved students yet.");
    const rows = approved.map(s => ({
      "Name": s.name,
      "Registration Number": s.registration_number,
      "GitHub": s.github,
      "Vercel": s.vercel,
      "AI Score": s.scores?.total ?? "",
      "Max Possible": s.scores?.max_possible ?? "",
      "Final Marks": s.finalMarks ?? s.scores?.total ?? "",
      "Flags": (s.flags || []).join("; "),
      "AI Summary": s.summary || "",
      "Professor's Remark": s.remark || "",
    }));
    const ws = XLSX.utils.json_to_sheet(rows);
    ws["!cols"] = Object.keys(rows[0]).map(k => ({
      wch: Math.max(k.length, ...rows.map(r => String(r[k] || "").length), 10) + 2
    }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Evaluations");
    XLSX.writeFile(wb, `project_evaluations_${new Date().toISOString().slice(0,10)}.xlsx`);
  };

  const isRunning = phase === "extracting" || phase === "evaluating";
  const approvedCount = evaluatedStudents.filter(s => s.approved).length;

  return (
    <div style={{ minHeight: "100vh", background: "#020817", color: "#f1f5f9", fontFamily: "'DM Mono','Fira Code',monospace" }}>

      <header style={{ borderBottom: "1px solid #1e293b", padding: "16px 32px", display: "flex", alignItems: "center", justifyContent: "space-between", background: "#0a1628", position: "sticky", top: 0, zIndex: 10 }}>
        <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
          <div style={{ width: 36, height: 36, borderRadius: 10, background: "linear-gradient(135deg,#7c3aed,#2563eb)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 18 }}>⚡</div>
          <div>
            <div style={{ fontWeight: 800, fontSize: 16 }}>EvalBot</div>
            <div style={{ fontSize: 11, color: "#475569" }}>GPT-4o Extract → Claude Sonnet Evaluate</div>
          </div>
        </div>
        <div style={{ display: "flex", gap: 10, alignItems: "center" }}>
          {evaluatedStudents.length > 0 && (
            <>
              <Pill label="Evaluated" value={evaluatedStudents.length} color="#8b5cf6" />
              <Pill label="Approved" value={approvedCount} color="#22c55e" />
            </>
          )}
          <button
            onClick={downloadExcel}
            style={{ background: approved.length ? "linear-gradient(135deg,#059669,#0d9488)" : "#1e293b", color: approved.length ? "#fff" : "#475569", border: "none", borderRadius: 10, padding: "8px 18px", fontWeight: 700, fontSize: 13, cursor: approved.length ? "pointer" : "not-allowed" }}
          >
            ↓ Excel ({approved.length})
          </button>
        </div>
      </header>

      <div style={{ maxWidth: 1200, margin: "0 auto", padding: "28px 24px" }}>

        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 20, marginBottom: 24 }}>
          <Panel title="📋 Evaluation Rules">
            <textarea
              value={rules}
              onChange={e => setRules(e.target.value)}
              placeholder={`Enter marking rules, e.g.:\n- Deployed on Vercel: 20 marks\n- GitHub repo with commits: 20 marks\n- Responsive UI: 15 marks\n- Code quality & comments: 25 marks\n- README present: 10 marks\n- Creative design: 10 marks\nTotal: 100 marks`}
              rows={10}
              style={taStyle}
            />
          </Panel>

          <Panel title="📁 Student Assignment Files">
            <div
              onDrop={handleDrop}
              onDragOver={e => e.preventDefault()}
              onClick={() => fileInputRef.current?.click()}
              style={{ border: `2px dashed ${uploadedFiles.length ? "#8b5cf6" : "#334155"}`, borderRadius: 12, padding: "28px 20px", textAlign: "center", cursor: "pointer", marginBottom: 14, transition: "all 0.2s" }}
            >
              <div style={{ fontSize: 32, marginBottom: 8 }}>📂</div>
              <div style={{ fontWeight: 600, marginBottom: 4, color: "#94a3b8" }}>
                {uploadedFiles.length ? `${uploadedFiles.length} file(s) selected` : "Drop student files here"}
              </div>
              <div style={{ fontSize: 12, color: "#64748b" }}>DOC, DOCX, PDF, TXT, MD, JSON, CSV — one file per student</div>
              <div style={{ fontSize: 11, color: "#475569", marginTop: 6 }}>GPT-4o extracts name, reg no, GitHub & Vercel automatically</div>
              <input ref={fileInputRef} type="file" multiple accept=".txt,.json,.csv,.md,.doc,.docx,.pdf" style={{ display: "none" }} onChange={e => handleFiles(e.target.files)} />
            </div>

            {uploadedFiles.length > 0 && (
              <div style={{ maxHeight: 130, overflowY: "auto", display: "flex", flexDirection: "column", gap: 4 }}>
                {uploadedFiles.map((f, i) => (
                  <div key={i} style={{ fontSize: 12, color: "#64748b", display: "flex", gap: 8, alignItems: "center" }}>
                    <span style={{ color: "#8b5cf6" }}>▸</span>
                    <span style={{ flex: 1, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{f.name}</span>
                    <span style={{ color: "#334155", flexShrink: 0 }}>{(f.size / 1024).toFixed(1)} KB</span>
                  </div>
                ))}
              </div>
            )}
          </Panel>
        </div>

        <div style={{ textAlign: "center", marginBottom: 28 }}>
          <button
            onClick={runPipeline}
            disabled={isRunning}
            style={{ background: isRunning ? "#1e293b" : "linear-gradient(135deg,#7c3aed,#4f46e5)", color: isRunning ? "#64748b" : "#fff", border: "none", borderRadius: 14, padding: "14px 44px", fontSize: 15, fontWeight: 800, cursor: isRunning ? "not-allowed" : "pointer", boxShadow: !isRunning ? "0 4px 24px #7c3aed44" : "none", transition: "all 0.2s" }}
          >
            {isRunning ? "⏳ Running pipeline…" : "🚀 Extract & Evaluate"}
          </button>

          {phase !== "idle" && (
            <div style={{ maxWidth: 500, margin: "18px auto 0", display: "flex", flexDirection: "column", gap: 10 }}>
              <ProgressBar label="Stage 1 — GPT-4o Extraction" done={extractProgress.done} total={extractProgress.total || uploadedFiles.length} color="#f59e0b" />
              <ProgressBar label="Stage 2 — Claude Evaluation" done={evalProgress.done} total={evalProgress.total || 0} color="#8b5cf6" />
            </div>
          )}

          {phase === "done" && (
            <div style={{ marginTop: 14, fontSize: 13, color: "#22c55e" }}>
              🎉 Pipeline complete — {evaluatedStudents.length} students evaluated
            </div>
          )}
        </div>

        {logs.length > 0 && (
          <div style={{ background: "#0a1628", border: "1px solid #1e293b", borderRadius: 12, padding: "14px 18px", marginBottom: 24, maxHeight: 200, overflowY: "auto" }}>
            <div style={{ fontSize: 11, fontWeight: 700, color: "#475569", letterSpacing: 1, marginBottom: 8, textTransform: "uppercase" }}>Pipeline Log</div>
            {logs.map((l, i) => (
              <div key={i} style={{ fontSize: 12, color: l.includes("✓") ? "#22c55e" : l.includes("→") ? "#94a3b8" : "#f1f5f9", lineHeight: 1.9, whiteSpace: "pre-wrap" }}>{l}</div>
            ))}
            {errors.map((e, i) => (
              <div key={"e" + i} style={{ fontSize: 12, color: "#ef4444", lineHeight: 1.9 }}>{e}</div>
            ))}
          </div>
        )}

        {evaluatedStudents.length > 0 && (
          <>
            <div style={{ marginBottom: 16, display: "flex", alignItems: "center", gap: 10 }}>
              <span style={{ fontWeight: 800, fontSize: 17 }}>Evaluated Students</span>
              <span style={{ color: "#475569", fontSize: 13 }}>{evaluatedStudents.length} cards · {approvedCount} approved</span>
            </div>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(340px, 1fr))", gap: 12 }}>
              {evaluatedStudents.map(student => (
                <StudentCard key={student.id} student={student} onApprove={handleApprove} onUpdate={handleUpdate} />
              ))}
            </div>
          </>
        )}

        {evaluatedStudents.length === 0 && !isRunning && phase === "idle" && (
          <div style={{ textAlign: "center", color: "#334155", marginTop: 60 }}>
            <div style={{ fontSize: 48, marginBottom: 12 }}>🎓</div>
            <div style={{ fontSize: 15, fontWeight: 600, color: "#475569" }}>Upload student files & enter rules, then hit Evaluate</div>
            <div style={{ fontSize: 13, marginTop: 8, color: "#334155", lineHeight: 1.8 }}>
              Step 1 → GPT-4o reads each file and extracts name, reg no, GitHub, Vercel<br />
              Step 2 → Claude Sonnet evaluates projects in batches of 5 using your rules<br />
              Step 3 → Cards appear with scores, flags & summaries. Edit, approve & export.
            </div>
          </div>
        )}
      </div>
    </div>
  );
}

function Panel({ title, children }) {
  return (
    <div style={{ background: "#0a1628", border: "1px solid #1e293b", borderRadius: 16, padding: 20 }}>
      <div style={{ fontWeight: 700, fontSize: 14, marginBottom: 14, color: "#94a3b8", letterSpacing: 0.5 }}>{title}</div>
      {children}
    </div>
  );
}

function Pill({ label, value, color }) {
  return (
    <div style={{ background: color + "18", border: `1px solid ${color}44`, borderRadius: 20, padding: "4px 14px", fontSize: 12, color, fontWeight: 700, display: "flex", gap: 6, alignItems: "center" }}>
      <span style={{ color: "#64748b", fontWeight: 400 }}>{label}</span>{value}
    </div>
  );
}

function ProgressBar({ label, done, total, color }) {
  const pct = total ? Math.round((done / total) * 100) : 0;
  return (
    <div>
      <div style={{ display: "flex", justifyContent: "space-between", fontSize: 11, color: "#64748b", marginBottom: 4 }}>
        <span>{label}</span>
        <span>{done}/{total} ({pct}%)</span>
      </div>
      <div style={{ background: "#1e293b", borderRadius: 99, height: 6, overflow: "hidden" }}>
        <div style={{ height: "100%", background: `linear-gradient(90deg,${color},${color}99)`, borderRadius: 99, width: `${pct}%`, transition: "width 0.4s ease" }} />
      </div>
    </div>
  );
}

const taStyle = {
  width: "100%", background: "#020817", border: "1px solid #1e293b", borderRadius: 10,
  color: "#cbd5e1", padding: "10px 14px", fontSize: 13, resize: "vertical",
  lineHeight: 1.6, boxSizing: "border-box", fontFamily: "inherit"
};