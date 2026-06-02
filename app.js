// BRAC Bank Procurement Evaluation System
// Version 1.0 — Standalone PWA

const { useState, useEffect, useRef, useCallback } = React;
const XLSX_LIB = window.XLSX;

// ─── CONSTANTS ───────────────────────────────────────────────────────────────
const SCORE_OPTIONS = [10, 8, 5, 0];
const SCORE_LABELS = { 10: "Full Compliance", 8: "Good Compliance", 5: "Partial Compliance", 0: "Non-Compliant" };
const ADMIN_PIN = "1234";
const STORAGE_KEY = "bracbank_procurement_v2";

// ─── HELPERS ─────────────────────────────────────────────────────────────────
const uid = () => Math.random().toString(36).slice(2, 9);
const sumArr = (arr) => arr.reduce((a, b) => a + b, 0);
const pct = (n, d) => d === 0 ? 0 : Math.round((n / d) * 1000) / 10;

function loadProjects() {
  try { return JSON.parse(localStorage.getItem(STORAGE_KEY) || "[]"); }
  catch { return []; }
}
function saveProjects(p) { localStorage.setItem(STORAGE_KEY, JSON.stringify(p)); }

function initialProject() {
  return {
    id: Date.now(), name: "", description: "",
    createdAt: new Date().toISOString(),
    weightages: { technical: 30, functional: 40, commercial: 30 },
    thresholds: { technical: 60, functional: 60 },
    technicalParams: [], functionalParams: [],
    vendors: [], evaluatorPassword: "eval2025",
    scores: {}, commercialBids: {}, locked: false,
  };
}

function computeResults(project) {
  const techMax = sumArr(project.technicalParams.map(p => p.marks));
  const funcMax = sumArr(project.functionalParams.map(p => p.marks));
  const vendors = project.vendors.map(v => {
    const ts = project.scores[v.id]?.technical || {};
    const fs = project.scores[v.id]?.functional || {};
    const techObt = sumArr(project.technicalParams.map(p => ts[p.id] ?? 0));
    const funcObt = sumArr(project.functionalParams.map(p => fs[p.id] ?? 0));
    const techPct = pct(techObt, techMax);
    const funcPct = pct(funcObt, funcMax);
    const techQ = techPct >= project.thresholds.technical;
    const funcQ = funcPct >= project.thresholds.functional;
    const qualified = techQ && funcQ;
    const tfScore = (techPct / 100) * project.weightages.technical + (funcPct / 100) * project.weightages.functional;
    return { id: v.id, name: v.name, tech: { obtained: techObt, max: techMax, pct: techPct, qualified: techQ }, func: { obtained: funcObt, max: funcMax, pct: funcPct, qualified: funcQ }, tfScore, qualified };
  });
  const qualified = vendors.filter(v => v.qualified);
  const bids = project.commercialBids;
  const prices = qualified.filter(v => bids[v.id] > 0).map(v => Number(bids[v.id]));
  const l1Price = prices.length > 0 ? Math.min(...prices) : 0;
  const withComm = qualified.map(v => {
    const bid = Number(bids[v.id] || 0);
    const cs = bid > 0 && l1Price > 0 ? Math.round((l1Price / bid) * project.weightages.commercial * 100) / 100 : 0;
    return { ...v, bid, commercialScore: cs, finalScore: v.tfScore + cs };
  });
  const final = [...withComm].sort((a, b) => b.finalScore - a.finalScore);
  return { all: [...vendors].sort((a, b) => b.tfScore - a.tfScore), qualified, final, l1Price };
}

// ─── EXCEL GENERATORS ────────────────────────────────────────────────────────
function dlIndividualSheet(project, vendor, type) {
  const params = type === "technical" ? project.technicalParams : project.functionalParams;
  const maxMarks = sumArr(params.map(p => p.marks));
  const wb = XLSX_LIB.utils.book_new();

  const infoRows = [
    ["BRAC BANK PLC — VENDOR EVALUATION SCORE SHEET"], [""],
    ["Project:", project.name], ["Vendor:", vendor.name],
    ["Evaluation:", type === "technical" ? "TECHNICAL" : "FUNCTIONAL"],
    ["Evaluator Name:", "________________________"],
    ["Designation:", "________________________"],
    ["Date:", "________________________"], [""],
    ["SCORING GUIDE:"], ["10 = Full Compliance"], ["8 = Good Compliance"],
    ["5 = Partial Compliance"], ["0 = Non-Compliant"], [""],
    ["⚠ Only enter scores in the Score column. Do not modify any other cell."],
    ["⚠ Use ONLY: 10, 8, 5, or 0"]
  ];
  const infoWs = XLSX_LIB.utils.aoa_to_sheet(infoRows);
  infoWs["!cols"] = [{ wch: 25 }, { wch: 50 }];
  XLSX_LIB.utils.book_append_sheet(wb, infoWs, "Instructions");

  const label = type === "technical" ? "Tech" : "Func";
  const headers = ["#", "Parameter Name", "Description", "Max Marks", "Score (10/8/5/0)", "Remarks"];
  const rows = params.map((p, i) => [i + 1, p.name, p.description || "", p.marks, "", ""]);
  const emptyRow = ["", "", "", "", "", ""];
  const totalRow = ["", "TOTAL MARKS", "", maxMarks, { f: `SUM(E3:E${rows.length + 2})` }, ""];
  const pctRow = ["", "SCORE PERCENTAGE", "", "", { f: `E${rows.length + 4}/D${rows.length + 4}*100` }, "%"];
  const ws = XLSX_LIB.utils.aoa_to_sheet([headers, ...rows, emptyRow, totalRow, pctRow]);
  ws["!cols"] = [{ wch: 4 }, { wch: 38 }, { wch: 42 }, { wch: 12 }, { wch: 18 }, { wch: 28 }];
  XLSX_LIB.utils.book_append_sheet(wb, ws, `${label} Score Sheet`);
  XLSX_LIB.writeFile(wb, `${project.name}_${vendor.name}_${label}_ScoreSheet.xlsx`);
}

function dlConsolidatedSheet(project, type) {
  const params = type === "technical" ? project.technicalParams : project.functionalParams;
  const maxMarks = sumArr(params.map(p => p.marks));
  const wb = XLSX_LIB.utils.book_new();
  const label = type === "technical" ? "Tech" : "Func";
  const headers = ["#", "Parameter Name", "Max Marks", ...project.vendors.map(v => v.name + " Score")];
  const rows = params.map((p, i) => [i + 1, p.name, p.marks, ...project.vendors.map(() => "")]);
  const totalRow = ["", "TOTAL", maxMarks, ...project.vendors.map(() => "")];
  const ws = XLSX_LIB.utils.aoa_to_sheet([headers, ...rows, [], totalRow]);
  ws["!cols"] = [{ wch: 4 }, { wch: 40 }, { wch: 12 }, ...project.vendors.map(() => ({ wch: 18 }))];
  XLSX_LIB.utils.book_append_sheet(wb, ws, `Consolidated ${label}`);
  XLSX_LIB.writeFile(wb, `${project.name}_Consolidated_${label}.xlsx`);
}

function dlFinalReport(project) {
  const results = computeResults(project);
  const wb = XLSX_LIB.utils.book_new();

  // Sheet 1: Config
  const cfgRows = [
    ["BRAC BANK PLC — PROCUREMENT EVALUATION REPORT"], [""],
    ["Project Name", project.name], ["Description", project.description],
    ["Report Generated", new Date().toLocaleString()], [""],
    ["WEIGHTAGE DISTRIBUTION"], ["Technical", project.weightages.technical + "%"],
    ["Functional", project.weightages.functional + "%"],
    ["Commercial", project.weightages.commercial + "%"], [""],
    ["QUALIFICATION THRESHOLDS"],
    ["Technical Minimum", project.thresholds.technical + "%"],
    ["Functional Minimum", project.thresholds.functional + "%"], [""],
    ["PARAMETER COUNTS"],
    ["Technical Parameters", project.technicalParams.length],
    ["Technical Max Marks", sumArr(project.technicalParams.map(p => p.marks))],
    ["Functional Parameters", project.functionalParams.length],
    ["Functional Max Marks", sumArr(project.functionalParams.map(p => p.marks))],
    ["Total Vendors", project.vendors.length],
    ["Qualified Vendors", results.qualified.length],
  ];
  const cfgWs = XLSX_LIB.utils.aoa_to_sheet(cfgRows);
  cfgWs["!cols"] = [{ wch: 28 }, { wch: 30 }];
  XLSX_LIB.utils.book_append_sheet(wb, cfgWs, "Project Configuration");

  // Sheet 2: TF Evaluation
  const tfHeaders = ["#", "Vendor", "Tech Obtained", "Tech Max", "Tech %", "Tech Status",
    "Func Obtained", "Func Max", "Func %", "Func Status", "TF Weighted Score", "Qualified"];
  const tfRows = results.all.map((v, i) => [
    i + 1, v.name, v.tech.obtained, v.tech.max, v.tech.pct + "%",
    v.tech.qualified ? "PASS" : "FAIL",
    v.func.obtained, v.func.max, v.func.pct + "%",
    v.func.qualified ? "PASS" : "FAIL",
    v.tfScore.toFixed(2), v.qualified ? "YES" : "NO"
  ]);
  const tfWs = XLSX_LIB.utils.aoa_to_sheet([tfHeaders, ...tfRows]);
  tfWs["!cols"] = tfHeaders.map(() => ({ wch: 16 }));
  XLSX_LIB.utils.book_append_sheet(wb, tfWs, "Techno-Functional Results");

  // Sheet 3: Commercial + Final
  const commHeaders = ["Rank", "Vendor", "Bid Amount (BDT)", "L1 Price (BDT)",
    "TF Score", "Commercial Score", "FINAL SCORE", "Recommendation"];
  const commRows = results.final.map((v, i) => [
    i + 1, v.name, v.bid || "N/A", results.l1Price || "N/A",
    v.tfScore.toFixed(2), v.commercialScore.toFixed(2),
    v.finalScore.toFixed(2), i === 0 ? "★ RECOMMENDED" : ""
  ]);
  const commWs = XLSX_LIB.utils.aoa_to_sheet([commHeaders, ...commRows]);
  commWs["!cols"] = commHeaders.map(() => ({ wch: 20 }));
  XLSX_LIB.utils.book_append_sheet(wb, commWs, "Final Ranking");

  // Sheet 4: Detailed scores
  const detHeaders = ["Vendor", "Type", "Parameter", "Max Marks", "Score Obtained"];
  const detRows = [];
  project.vendors.forEach(v => {
    project.technicalParams.forEach(p => {
      detRows.push([v.name, "Technical", p.name, p.marks, project.scores[v.id]?.technical?.[p.id] ?? "Not scored"]);
    });
    project.functionalParams.forEach(p => {
      detRows.push([v.name, "Functional", p.name, p.marks, project.scores[v.id]?.functional?.[p.id] ?? "Not scored"]);
    });
  });
  const detWs = XLSX_LIB.utils.aoa_to_sheet([detHeaders, ...detRows]);
  detWs["!cols"] = [{ wch: 24 }, { wch: 14 }, { wch: 42 }, { wch: 12 }, { wch: 16 }];
  XLSX_LIB.utils.book_append_sheet(wb, detWs, "Detailed Score Breakdown");

  XLSX_LIB.writeFile(wb, `${project.name}_Final_Evaluation_Report.xlsx`);
}

// ─── STYLES ──────────────────────────────────────────────────────────────────
const C = {
  navy: "#1A1A2E", gold: "#C8A95B", cream: "#F7F5F0",
  white: "#FFFFFF", border: "#E0DDD8", muted: "#7A8A9A",
  green: "#2E7D32", red: "#C62828", lightGreen: "#E8F5E9",
  lightRed: "#FFEBEE", lightGold: "#FFF8E7",
};

const S = {
  app: { minHeight: "100vh", background: C.cream, fontFamily: "'Palatino Linotype','Book Antiqua',Palatino,serif", color: C.navy },
  header: { background: C.navy, padding: "14px 16px", display: "flex", alignItems: "center", justifyContent: "space-between", position: "sticky", top: 0, zIndex: 100, boxShadow: "0 2px 8px rgba(0,0,0,0.3)" },
  card: { background: C.white, border: `1px solid ${C.border}`, borderRadius: 8, padding: "16px", marginBottom: 12, boxShadow: "0 1px 3px rgba(0,0,0,0.05)" },
  input: { width: "100%", padding: "10px 12px", border: `1px solid ${C.border}`, borderRadius: 6, fontSize: 14, fontFamily: "inherit", background: "#FAFAF8", color: C.navy, outline: "none", boxSizing: "border-box" },
  btnPrimary: { background: C.navy, color: C.gold, border: "none", borderRadius: 6, padding: "11px 18px", fontSize: 13, cursor: "pointer", fontFamily: "inherit", fontWeight: "bold", letterSpacing: "0.04em" },
  btnGold: { background: C.gold, color: C.navy, border: "none", borderRadius: 6, padding: "11px 18px", fontSize: 13, cursor: "pointer", fontFamily: "inherit", fontWeight: "bold" },
  btnOutline: { background: "transparent", color: C.navy, border: `1px solid ${C.border}`, borderRadius: 6, padding: "9px 16px", fontSize: 13, cursor: "pointer", fontFamily: "inherit" },
  btnSm: { background: "#F5F0E8", color: C.navy, border: `1px solid ${C.border}`, borderRadius: 4, padding: "5px 10px", fontSize: 12, cursor: "pointer" },
  btnDanger: { background: "#FFF0F0", color: C.red, border: "1px solid #F5C6C6", borderRadius: 4, padding: "4px 9px", fontSize: 12, cursor: "pointer" },
  sectionTitle: { fontSize: 11, letterSpacing: "0.14em", textTransform: "uppercase", color: C.muted, marginBottom: 14, fontWeight: "bold" },
  th: { textAlign: "left", padding: "9px 10px", background: C.navy, color: C.gold, fontSize: 11, letterSpacing: "0.08em", textTransform: "uppercase" },
  td: { padding: "9px 10px", borderBottom: `1px solid #F0EDE8`, verticalAlign: "middle", fontSize: 13 },
  badge: (c) => ({ display: "inline-block", padding: "2px 9px", borderRadius: 10, fontSize: 11, fontWeight: "bold",
    background: c === "green" ? C.lightGreen : c === "red" ? C.lightRed : c === "gold" ? C.lightGold : "#F0F0F0",
    color: c === "green" ? C.green : c === "red" ? C.red : c === "gold" ? "#8B6914" : "#666" }),
};

// ─── NOTIFICATION ─────────────────────────────────────────────────────────────
function Notif({ n }) {
  if (!n) return null;
  return (
    <div style={{ position: "fixed", top: 70, left: "50%", transform: "translateX(-50%)", zIndex: 999,
      background: n.type === "error" ? C.lightRed : C.lightGreen,
      border: `1px solid ${n.type === "error" ? "#EF9A9A" : "#A5D6A7"}`,
      color: n.type === "error" ? C.red : C.green,
      borderRadius: 8, padding: "10px 20px", fontSize: 13, boxShadow: "0 4px 16px rgba(0,0,0,0.15)",
      maxWidth: "90vw", textAlign: "center"
    }}>{n.msg}</div>
  );
}

// ─── DASHBOARD ───────────────────────────────────────────────────────────────
function Dashboard({ projects, adminUnlocked, onLogin, onLogout, pinInput, setPinInput, pinError, onOpenProject, onNewProject, onDeleteProject }) {
  return (
    <div style={S.app}>
      <div style={S.header}>
        <div>
          <div style={{ color: C.gold, fontSize: 16, fontWeight: "bold", letterSpacing: "0.05em" }}>BRAC Bank · Procurement</div>
          <div style={{ color: C.muted, fontSize: 10, letterSpacing: "0.14em", textTransform: "uppercase" }}>Vendor Evaluation System</div>
        </div>
        {!adminUnlocked ? (
          <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
            <input type="password" placeholder="PIN" value={pinInput}
              onChange={e => setPinInput(e.target.value)}
              onKeyDown={e => e.key === "Enter" && onLogin()}
              style={{ ...S.input, width: 80, padding: "7px 10px", background: "#2A2D3E", color: "#E8E0D0", border: "1px solid #3A3D5E", fontSize: 13 }} />
            <button onClick={onLogin} style={S.btnGold}>Login</button>
          </div>
        ) : (
          <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
            <span style={{ color: "#7EB8A4", fontSize: 11 }}>● Admin</span>
            <button onClick={onLogout} style={{ ...S.btnOutline, color: C.muted, borderColor: "#3A3D5E", fontSize: 12, padding: "6px 12px" }}>Logout</button>
          </div>
        )}
      </div>

      <div style={{ padding: "20px 16px", maxWidth: 700, margin: "0 auto" }}>
        {pinError && <div style={{ color: C.red, fontSize: 12, marginBottom: 10 }}>{pinError}</div>}

        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16 }}>
          <h2 style={{ fontSize: 18, fontWeight: "normal" }}>Projects ({projects.length})</h2>
          {adminUnlocked && <button onClick={onNewProject} style={S.btnPrimary}>+ New Project</button>}
        </div>

        {projects.length === 0 && (
          <div style={{ ...S.card, textAlign: "center", padding: 40, color: C.muted }}>
            <div style={{ fontSize: 36, marginBottom: 10 }}>📋</div>
            <div style={{ fontSize: 14 }}>No projects yet.</div>
            <div style={{ fontSize: 12, marginTop: 4 }}>Login as Admin to create one.</div>
          </div>
        )}

        {projects.map(p => {
          const wSum = sumArr(Object.values(p.weightages));
          return (
            <div key={p.id} style={{ ...S.card, cursor: "pointer" }} onClick={() => onOpenProject(p.id)}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start" }}>
                <div style={{ flex: 1 }}>
                  <div style={{ fontSize: 15, fontWeight: "bold", marginBottom: 4 }}>{p.name || "Untitled Project"}</div>
                  {p.description && <div style={{ fontSize: 12, color: C.muted, marginBottom: 8 }}>{p.description}</div>}
                  <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
                    <span style={S.badge("gold")}>T:{p.weightages.technical}% F:{p.weightages.functional}% C:{p.weightages.commercial}%</span>
                    <span style={S.badge(p.locked ? "green" : "")}>{p.locked ? "🔒 Locked" : "⚙ Draft"}</span>
                    <span style={S.badge("")}>{p.vendors.length} vendors</span>
                    <span style={S.badge("")}>{p.technicalParams.length}T / {p.functionalParams.length}F params</span>
                  </div>
                </div>
                {adminUnlocked && (
                  <button style={{ ...S.btnDanger, marginLeft: 8, flexShrink: 0 }}
                    onClick={e => { e.stopPropagation(); if (confirm("Delete project?")) onDeleteProject(p.id); }}>✕</button>
                )}
              </div>
            </div>
          );
        })}
      </div>
    </div>
  );
}

// ─── PROJECT VIEW ─────────────────────────────────────────────────────────────
function ProjectView({ project, adminUnlocked, updateProject, onBack, notify }) {
  const [tab, setTab] = useState("setup");
  const [scopeText, setScopeText] = useState("");
  const [generating, setGenerating] = useState(false);
  const [newParam, setNewParam] = useState({ name: "", description: "", marks: 10 });
  const [newVendor, setNewVendor] = useState({ name: "", contact: "" });
  const [addingParamType, setAddingParamType] = useState(null);

  const techMax = sumArr(project.technicalParams.map(p => p.marks));
  const funcMax = sumArr(project.functionalParams.map(p => p.marks));
  const wTotal = sumArr(Object.values(project.weightages));
  const results = computeResults(project);
  const canEdit = adminUnlocked && !project.locked;

  const upd = (fn) => updateProject(fn);

  const generateParams = async (type) => {
    if (!scopeText.trim()) { notify("Paste your scope text first", "error"); return; }
    const count = type === "technical" ? 50 : 100;
    setGenerating(true);
    try {
      const res = await fetch("https://api.anthropic.com/v1/messages", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          model: "claude-sonnet-4-20250514", max_tokens: 1000,
          messages: [{ role: "user", content: `You are a senior procurement specialist at BRAC Bank Bangladesh. Based on this scope of work, generate exactly ${count} ${type} evaluation parameters.\n\nSCOPE:\n${scopeText.slice(0, 3000)}\n\nReturn ONLY a JSON array of exactly ${count} objects. Each object: {"name": "concise param name max 8 words", "description": "what is evaluated in one sentence", "marks": 10}\nNo markdown, no backticks, no explanation. Only raw JSON array.` }]
        })
      });
      const data = await res.json();
      const text = data.content?.map(c => c.text || "").join("").trim().replace(/```json|```/g, "").trim();
      const params = JSON.parse(text).map(p => ({ ...p, id: uid(), marks: 10 }));
      upd(prev => ({ ...prev, [type === "technical" ? "technicalParams" : "functionalParams"]: params }));
      notify(`✓ Generated ${params.length} ${type} parameters`);
    } catch (e) {
      notify("Generation failed. Check scope text and try again.", "error");
    }
    setGenerating(false);
  };

  const addParam = (type) => {
    if (!newParam.name.trim()) return;
    const p = { id: uid(), name: newParam.name.trim(), description: newParam.description.trim(), marks: Number(newParam.marks) || 10 };
    upd(prev => ({ ...prev, [type === "technical" ? "technicalParams" : "functionalParams"]: [...(type === "technical" ? prev.technicalParams : prev.functionalParams), p] }));
    setNewParam({ name: "", description: "", marks: 10 });
    setAddingParamType(null);
  };

  const removeParam = (type, id) => upd(prev => ({
    ...prev, [type === "technical" ? "technicalParams" : "functionalParams"]:
      (type === "technical" ? prev.technicalParams : prev.functionalParams).filter(p => p.id !== id)
  }));

  const setScore = (vendorId, type, paramId, val) => {
    const score = Number(val);
    upd(prev => ({ ...prev, scores: { ...prev.scores, [vendorId]: { ...(prev.scores[vendorId] || {}), [type]: { ...((prev.scores[vendorId] || {})[type] || {}), [paramId]: score } } } }));
  };

  const tabs = [
    { id: "setup", label: "⚙ Setup" },
    { id: "params", label: "📋 Params" },
    { id: "vendors", label: "🏢 Vendors" },
    { id: "sheets", label: "📥 Sheets" },
    { id: "scoring", label: "✏ Scoring" },
    { id: "commercial", label: "💰 Commercial" },
    { id: "results", label: "🏆 Results" },
  ];

  return (
    <div style={S.app}>
      <div style={S.header}>
        <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
          <button onClick={onBack} style={{ background: "none", border: "none", color: C.muted, cursor: "pointer", fontSize: 20, padding: "0 4px" }}>←</button>
          <div>
            <div style={{ color: C.gold, fontSize: 14, fontWeight: "bold" }}>{project.name || "New Project"}</div>
            <div style={{ color: C.muted, fontSize: 10, textTransform: "uppercase", letterSpacing: "0.1em" }}>Procurement Evaluation</div>
          </div>
        </div>
        {adminUnlocked && (
          <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
            <span style={{ ...S.badge(project.locked ? "green" : "gold"), fontSize: 10 }}>{project.locked ? "🔒" : "✏"}</span>
            {!project.locked
              ? <button style={{ ...S.btnGold, padding: "7px 14px", fontSize: 12 }} onClick={() => { upd(p => ({ ...p, locked: true })); notify("Project locked & ready to issue"); }}>Lock</button>
              : <button style={{ ...S.btnOutline, padding: "7px 12px", fontSize: 12 }} onClick={() => { upd(p => ({ ...p, locked: false })); notify("Project unlocked"); }}>Unlock</button>
            }
          </div>
        )}
      </div>

      {/* Tab bar */}
      <div style={{ background: C.white, borderBottom: `1px solid ${C.border}`, overflowX: "auto", whiteSpace: "nowrap" }}>
        {tabs.map(t => (
          <button key={t.id} onClick={() => setTab(t.id)} style={{
            display: "inline-block", background: "none", border: "none",
            borderBottom: tab === t.id ? `2px solid ${C.gold}` : "2px solid transparent",
            color: tab === t.id ? C.navy : C.muted,
            padding: "12px 14px", fontSize: 12, cursor: "pointer",
            fontFamily: "inherit", fontWeight: tab === t.id ? "bold" : "normal",
          }}>{t.label}</button>
        ))}
      </div>

      <div style={{ padding: "16px", maxWidth: 750, margin: "0 auto" }}>

        {/* ── SETUP ── */}
        {tab === "setup" && (
          <div>
            <div style={S.card}>
              <div style={S.sectionTitle}>Project Details</div>
              <div style={{ display: "grid", gap: 12 }}>
                <div>
                  <label style={{ fontSize: 11, color: C.muted, display: "block", marginBottom: 5 }}>Project Name</label>
                  <input style={S.input} value={project.name} disabled={!canEdit}
                    onChange={e => upd(p => ({ ...p, name: e.target.value }))}
                    placeholder="e.g. Core Banking System Procurement 2025" />
                </div>
                <div>
                  <label style={{ fontSize: 11, color: C.muted, display: "block", marginBottom: 5 }}>Description</label>
                  <input style={S.input} value={project.description} disabled={!canEdit}
                    onChange={e => upd(p => ({ ...p, description: e.target.value }))}
                    placeholder="Brief description" />
                </div>
              </div>
            </div>

            <div style={S.card}>
              <div style={S.sectionTitle}>Weightage Distribution</div>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 12 }}>
                {["technical", "functional", "commercial"].map(key => (
                  <div key={key} style={{ textAlign: "center" }}>
                    <label style={{ fontSize: 11, color: C.muted, display: "block", marginBottom: 6, textTransform: "capitalize" }}>{key}</label>
                    <input type="number" min="0" max="100" disabled={!canEdit}
                      style={{ ...S.input, fontSize: 22, textAlign: "center", color: C.gold, fontWeight: "bold", padding: "10px 8px" }}
                      value={project.weightages[key]}
                      onChange={e => upd(p => ({ ...p, weightages: { ...p.weightages, [key]: Number(e.target.value) } }))} />
                    <div style={{ fontSize: 10, color: C.muted, marginTop: 3 }}>%</div>
                  </div>
                ))}
              </div>
              <div style={{ marginTop: 10, fontSize: 13, textAlign: "center", color: wTotal === 100 ? C.green : C.red, fontWeight: "bold" }}>
                {wTotal === 100 ? "✓ Weightages correct (100%)" : `⚠ Total: ${wTotal}% — must equal 100%`}
              </div>
            </div>

            <div style={S.card}>
              <div style={S.sectionTitle}>Qualification Thresholds</div>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
                {["technical", "functional"].map(key => (
                  <div key={key} style={{ textAlign: "center" }}>
                    <label style={{ fontSize: 11, color: C.muted, display: "block", marginBottom: 6 }}>Min {key.charAt(0).toUpperCase() + key.slice(1)} %</label>
                    <input type="number" min="0" max="100" disabled={!canEdit}
                      style={{ ...S.input, fontSize: 22, textAlign: "center", fontWeight: "bold", padding: "10px 8px" }}
                      value={project.thresholds[key]}
                      onChange={e => upd(p => ({ ...p, thresholds: { ...p.thresholds, [key]: Number(e.target.value) } }))} />
                  </div>
                ))}
              </div>
            </div>

            <div style={S.card}>
              <div style={S.sectionTitle}>Evaluator Sheet Password</div>
              <input style={{ ...S.input, maxWidth: 220 }} value={project.evaluatorPassword} disabled={!canEdit}
                onChange={e => upd(p => ({ ...p, evaluatorPassword: e.target.value }))} />
              <div style={{ fontSize: 11, color: C.muted, marginTop: 6 }}>Share with evaluation committee</div>
            </div>
          </div>
        )}

        {/* ── PARAMS ── */}
        {tab === "params" && (
          <div>
            {canEdit && (
              <div style={S.card}>
                <div style={S.sectionTitle}>AI Parameter Generation from Scope</div>
                <textarea style={{ ...S.input, height: 100, resize: "vertical" }}
                  placeholder="Paste your RFP / Scope of Work text here. AI will extract evaluation parameters automatically."
                  value={scopeText} onChange={e => setScopeText(e.target.value)} />
                <div style={{ display: "flex", gap: 10, marginTop: 10, flexWrap: "wrap" }}>
                  <button style={S.btnPrimary} onClick={() => generateParams("technical")} disabled={generating}>
                    {generating ? "Generating..." : "Generate 50 Technical"}
                  </button>
                  <button style={S.btnGold} onClick={() => generateParams("functional")} disabled={generating}>
                    {generating ? "Generating..." : "Generate 100 Functional"}
                  </button>
                </div>
              </div>
            )}

            {["technical", "functional"].map(type => {
              const params = type === "technical" ? project.technicalParams : project.functionalParams;
              const max = sumArr(params.map(p => p.marks));
              return (
                <div key={type} style={S.card}>
                  <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 12 }}>
                    <div style={S.sectionTitle} style={{ ...S.sectionTitle, margin: 0 }}>{type.charAt(0).toUpperCase() + type.slice(1)}</div>
                    <span style={S.badge("gold")}>{params.length} params · {max} marks</span>
                  </div>
                  <div style={{ maxHeight: 280, overflowY: "auto", marginBottom: 10 }}>
                    <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
                      <thead><tr>
                        <th style={{ ...S.th, width: 28 }}>#</th>
                        <th style={S.th}>Parameter</th>
                        <th style={{ ...S.th, textAlign: "center", width: 56 }}>Marks</th>
                        {canEdit && <th style={{ ...S.th, width: 32 }}></th>}
                      </tr></thead>
                      <tbody>
                        {params.map((p, i) => (
                          <tr key={p.id} style={{ background: i % 2 === 0 ? "#FAFAF8" : C.white }}>
                            <td style={{ ...S.td, color: C.muted, width: 28 }}>{i + 1}</td>
                            <td style={S.td}>
                              {canEdit
                                ? <input style={{ ...S.input, padding: "3px 6px", fontSize: 12 }} value={p.name}
                                  onChange={e => upd(prev => ({ ...prev, [type === "technical" ? "technicalParams" : "functionalParams"]: (type === "technical" ? prev.technicalParams : prev.functionalParams).map(x => x.id === p.id ? { ...x, name: e.target.value } : x) }))} />
                                : <span>{p.name}</span>}
                              {p.description && <div style={{ fontSize: 10, color: C.muted, marginTop: 2 }}>{p.description}</div>}
                            </td>
                            <td style={{ ...S.td, textAlign: "center", width: 56 }}>
                              {canEdit
                                ? <input type="number" style={{ ...S.input, width: 50, textAlign: "center", padding: "3px 4px", fontSize: 12 }} value={p.marks}
                                  onChange={e => upd(prev => ({ ...prev, [type === "technical" ? "technicalParams" : "functionalParams"]: (type === "technical" ? prev.technicalParams : prev.functionalParams).map(x => x.id === p.id ? { ...x, marks: Number(e.target.value) } : x) }))} />
                                : <span style={{ fontWeight: "bold", color: C.gold }}>{p.marks}</span>}
                            </td>
                            {canEdit && <td style={{ ...S.td, width: 32 }}><button style={S.btnDanger} onClick={() => removeParam(type, p.id)}>✕</button></td>}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                  {canEdit && (
                    addingParamType === type ? (
                      <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
                        <input style={S.input} placeholder="Parameter name *" value={newParam.name} onChange={e => setNewParam(x => ({ ...x, name: e.target.value }))} />
                        <input style={S.input} placeholder="Description (optional)" value={newParam.description} onChange={e => setNewParam(x => ({ ...x, description: e.target.value }))} />
                        <div style={{ display: "flex", gap: 8 }}>
                          <input type="number" style={{ ...S.input, width: 80 }} placeholder="Marks" value={newParam.marks} onChange={e => setNewParam(x => ({ ...x, marks: e.target.value }))} />
                          <button style={S.btnPrimary} onClick={() => addParam(type)}>Add</button>
                          <button style={S.btnOutline} onClick={() => setAddingParamType(null)}>Cancel</button>
                        </div>
                      </div>
                    ) : (
                      <button style={S.btnSm} onClick={() => setAddingParamType(type)}>+ Add Parameter</button>
                    )
                  )}
                </div>
              );
            })}
          </div>
        )}

        {/* ── VENDORS ── */}
        {tab === "vendors" && (
          <div>
            <div style={S.card}>
              <div style={S.sectionTitle}>Registered Vendors ({project.vendors.length})</div>
              {project.vendors.length === 0 && <div style={{ color: C.muted, fontSize: 13 }}>No vendors added yet.</div>}
              {project.vendors.map((v, i) => (
                <div key={v.id} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "10px 12px", background: i % 2 === 0 ? "#FAFAF8" : C.white, borderRadius: 6, marginBottom: 6 }}>
                  <div>
                    <div style={{ fontSize: 14, fontWeight: "bold" }}>{v.name}</div>
                    {v.contact && <div style={{ fontSize: 11, color: C.muted }}>{v.contact}</div>}
                  </div>
                  {adminUnlocked && <button style={S.btnDanger} onClick={() => upd(p => ({ ...p, vendors: p.vendors.filter(x => x.id !== v.id) }))}>✕</button>}
                </div>
              ))}
              {adminUnlocked && (
                <div style={{ display: "flex", flexDirection: "column", gap: 8, marginTop: 12 }}>
                  <input style={S.input} placeholder="Vendor name *" value={newVendor.name} onChange={e => setNewVendor(x => ({ ...x, name: e.target.value }))} />
                  <input style={S.input} placeholder="Contact person / email" value={newVendor.contact} onChange={e => setNewVendor(x => ({ ...x, contact: e.target.value }))} />
                  <button style={S.btnPrimary} onClick={() => { if (!newVendor.name.trim()) return; upd(p => ({ ...p, vendors: [...p.vendors, { id: uid(), ...newVendor }] })); setNewVendor({ name: "", contact: "" }); }}>+ Add Vendor</button>
                </div>
              )}
            </div>
          </div>
        )}

        {/* ── SHEETS ── */}
        {tab === "sheets" && (
          <div>
            <div style={S.card}>
              <div style={S.sectionTitle}>Consolidated Score Sheets</div>
              <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
                <button style={S.btnPrimary} onClick={() => { dlConsolidatedSheet(project, "technical"); notify("Downloaded Technical consolidated sheet"); }}>
                  📥 Technical ({techMax} marks)
                </button>
                <button style={S.btnGold} onClick={() => { dlConsolidatedSheet(project, "functional"); notify("Downloaded Functional consolidated sheet"); }}>
                  📥 Functional ({funcMax} marks)
                </button>
              </div>
            </div>
            <div style={S.card}>
              <div style={S.sectionTitle}>Individual Vendor Score Sheets</div>
              {project.vendors.length === 0 && <div style={{ color: C.muted, fontSize: 13 }}>Add vendors first.</div>}
              {project.vendors.map(v => (
                <div key={v.id} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "10px 12px", border: `1px solid ${C.border}`, borderRadius: 6, marginBottom: 8 }}>
                  <span style={{ fontWeight: "bold", fontSize: 13 }}>{v.name}</span>
                  <div style={{ display: "flex", gap: 8 }}>
                    <button style={{ ...S.btnSm, fontSize: 11 }} onClick={() => { dlIndividualSheet(project, v, "technical"); notify(`Downloaded Technical sheet for ${v.name}`); }}>📥 Tech</button>
                    <button style={{ ...S.btnSm, fontSize: 11 }} onClick={() => { dlIndividualSheet(project, v, "functional"); notify(`Downloaded Functional sheet for ${v.name}`); }}>📥 Func</button>
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}

        {/* ── SCORING ── */}
        {tab === "scoring" && (
          <div>
            {project.vendors.map(vendor => {
              return (
                <div key={vendor.id} style={S.card}>
                  <div style={{ fontSize: 15, fontWeight: "bold", marginBottom: 12, color: C.navy }}>{vendor.name}</div>
                  {["technical", "functional"].map(type => {
                    const params = type === "technical" ? project.technicalParams : project.functionalParams;
                    const vs = project.scores[vendor.id]?.[type] || {};
                    const obtained = sumArr(params.map(p => vs[p.id] ?? 0));
                    const max = sumArr(params.map(p => p.marks));
                    const scored = params.filter(p => vs[p.id] !== undefined).length;
                    const sp = pct(obtained, max);
                    const threshold = project.thresholds[type];
                    return (
                      <div key={type} style={{ marginBottom: 16 }}>
                        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 8 }}>
                          <span style={{ fontSize: 11, textTransform: "uppercase", letterSpacing: "0.1em", color: C.muted }}>{type}</span>
                          <div style={{ display: "flex", gap: 6 }}>
                            <span style={{ fontSize: 11, color: C.muted }}>{scored}/{params.length}</span>
                            <span style={S.badge(sp >= threshold ? "green" : "red")}>{obtained}/{max} ({sp}%)</span>
                          </div>
                        </div>
                        <div style={{ maxHeight: 240, overflowY: "auto" }}>
                          <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
                            <thead><tr>
                              <th style={{ ...S.th, width: 28 }}>#</th>
                              <th style={S.th}>Parameter</th>
                              <th style={{ ...S.th, textAlign: "center", width: 48 }}>Max</th>
                              <th style={{ ...S.th, textAlign: "center", width: 130 }}>Score</th>
                            </tr></thead>
                            <tbody>
                              {params.map((p, i) => (
                                <tr key={p.id} style={{ background: i % 2 === 0 ? "#FAFAF8" : C.white }}>
                                  <td style={{ ...S.td, color: C.muted, width: 28 }}>{i + 1}</td>
                                  <td style={S.td}>{p.name}</td>
                                  <td style={{ ...S.td, textAlign: "center", color: C.gold, fontWeight: "bold" }}>{p.marks}</td>
                                  <td style={{ ...S.td, textAlign: "center" }}>
                                    <select value={vs[p.id] ?? ""} onChange={e => setScore(vendor.id, type, p.id, e.target.value)}
                                      style={{ padding: "4px 6px", border: `1px solid ${C.border}`, borderRadius: 4, fontFamily: "inherit", fontSize: 12, cursor: "pointer", width: 120,
                                        background: vs[p.id] === undefined ? C.white : vs[p.id] === 10 ? "#E8F5E9" : vs[p.id] === 0 ? "#FFEBEE" : "#FFF8E7" }}>
                                      <option value="">—</option>
                                      {SCORE_OPTIONS.map(s => <option key={s} value={s}>{s} — {SCORE_LABELS[s]}</option>)}
                                    </select>
                                  </td>
                                </tr>
                              ))}
                            </tbody>
                          </table>
                        </div>
                      </div>
                    );
                  })}
                </div>
              );
            })}
          </div>
        )}

        {/* ── COMMERCIAL ── */}
        {tab === "commercial" && (
          <div>
            <div style={S.card}>
              <div style={S.sectionTitle}>Techno-Functional Qualification</div>
              <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
                <thead><tr>
                  <th style={S.th}>Vendor</th>
                  <th style={{ ...S.th, textAlign: "center" }}>Tech</th>
                  <th style={{ ...S.th, textAlign: "center" }}>Func</th>
                  <th style={{ ...S.th, textAlign: "center" }}>TF Score</th>
                  <th style={{ ...S.th, textAlign: "center" }}>Status</th>
                </tr></thead>
                <tbody>
                  {results.all.map((v, i) => (
                    <tr key={v.id} style={{ background: i % 2 === 0 ? "#FAFAF8" : C.white }}>
                      <td style={S.td}>{v.name}</td>
                      <td style={{ ...S.td, textAlign: "center" }}><span style={S.badge(v.tech.qualified ? "green" : "red")}>{v.tech.pct}%</span></td>
                      <td style={{ ...S.td, textAlign: "center" }}><span style={S.badge(v.func.qualified ? "green" : "red")}>{v.func.pct}%</span></td>
                      <td style={{ ...S.td, textAlign: "center", fontWeight: "bold" }}>{v.tfScore.toFixed(2)}</td>
                      <td style={{ ...S.td, textAlign: "center" }}><span style={S.badge(v.qualified ? "green" : "red")}>{v.qualified ? "✓" : "✗"}</span></td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            <div style={S.card}>
              <div style={S.sectionTitle}>Bid Entry — Qualified Vendors</div>
              <div style={{ fontSize: 11, color: C.muted, marginBottom: 12 }}>Formula: (L1 ÷ Vendor Bid) × {project.weightages.commercial}</div>
              {results.qualified.length === 0 && <div style={{ color: C.muted, fontSize: 13 }}>No qualified vendors yet.</div>}
              {results.qualified.map(v => {
                const bid = project.commercialBids[v.id];
                const cs = bid && results.l1Price ? Math.round((results.l1Price / bid) * project.weightages.commercial * 100) / 100 : null;
                return (
                  <div key={v.id} style={{ marginBottom: 12 }}>
                    <div style={{ fontSize: 13, fontWeight: "bold", marginBottom: 5 }}>{v.name}</div>
                    <div style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" }}>
                      <span style={{ fontSize: 12, color: C.muted }}>BDT</span>
                      <input type="number" min="0" style={{ ...S.input, width: 180 }} placeholder="Bid amount"
                        value={project.commercialBids[v.id] || ""}
                        onChange={e => upd(p => ({ ...p, commercialBids: { ...p.commercialBids, [v.id]: Number(e.target.value) } }))} />
                      {cs !== null && <span style={S.badge("gold")}>Score: {cs.toFixed(2)}</span>}
                    </div>
                  </div>
                );
              })}
              {results.l1Price > 0 && <div style={{ fontSize: 12, color: C.green, marginTop: 8 }}>L1 Price: BDT {results.l1Price.toLocaleString()}</div>}
            </div>
          </div>
        )}

        {/* ── RESULTS ── */}
        {tab === "results" && (
          <div>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 12 }}>
              <span style={{ fontSize: 15, fontWeight: "bold" }}>Final Ranking</span>
              <button style={S.btnGold} onClick={() => { dlFinalReport(project); notify("Downloaded Final Report"); }}>📥 Download Excel</button>
            </div>

            {results.final.length === 0 && (
              <div style={{ ...S.card, textAlign: "center", color: C.muted, padding: 32 }}>
                Complete scoring and commercial entries to see rankings.
              </div>
            )}

            {results.final.map((v, i) => (
              <div key={v.id} style={{ ...S.card, background: i === 0 ? C.lightGold : C.white, border: i === 0 ? `1px solid #F0D080` : `1px solid ${C.border}`, padding: "14px 16px" }}>
                <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
                  <div style={{ width: 34, height: 34, borderRadius: "50%", background: i === 0 ? C.gold : "#E0DDD8", color: i === 0 ? C.navy : C.muted, display: "flex", alignItems: "center", justifyContent: "center", fontWeight: "bold", fontSize: 15, flexShrink: 0 }}>{i + 1}</div>
                  <div style={{ flex: 1 }}>
                    <div style={{ fontSize: 14, fontWeight: "bold" }}>{v.name} {i === 0 && <span style={S.badge("gold")}>RECOMMENDED</span>}</div>
                    <div style={{ fontSize: 11, color: C.muted, marginTop: 3, display: "flex", gap: 12, flexWrap: "wrap" }}>
                      <span>Tech {v.tech.pct}%</span>
                      <span>Func {v.func.pct}%</span>
                      <span>TF: {v.tfScore.toFixed(2)}</span>
                      <span>Comm: {v.commercialScore.toFixed(2)}</span>
                    </div>
                  </div>
                  <div style={{ textAlign: "right" }}>
                    <div style={{ fontSize: 20, fontWeight: "bold", color: i === 0 ? "#8B6914" : C.navy }}>{v.finalScore.toFixed(2)}</div>
                    <div style={{ fontSize: 10, color: C.muted }}>/ 100</div>
                  </div>
                </div>
              </div>
            ))}

            <div style={S.card}>
              <div style={S.sectionTitle}>Configuration Summary</div>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 6, fontSize: 12 }}>
                {[
                  ["Technical Weight", project.weightages.technical + "%"],
                  ["Functional Weight", project.weightages.functional + "%"],
                  ["Commercial Weight", project.weightages.commercial + "%"],
                  ["Tech Threshold", project.thresholds.technical + "%"],
                  ["Func Threshold", project.thresholds.functional + "%"],
                  ["Tech Params", `${project.technicalParams.length} (${techMax} marks)`],
                  ["Func Params", `${project.functionalParams.length} (${funcMax} marks)`],
                  ["Total Vendors", project.vendors.length],
                  ["Qualified", results.qualified.length],
                  ["Disqualified", results.all.length - results.qualified.length],
                ].map(([k, val]) => (
                  <React.Fragment key={k}>
                    <div style={{ color: C.muted }}>{k}</div>
                    <div style={{ fontWeight: "bold" }}>{val}</div>
                  </React.Fragment>
                ))}
              </div>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}

// ─── ROOT ─────────────────────────────────────────────────────────────────────
function App() {
  const [projects, setProjects] = useState(loadProjects);
  const [currentId, setCurrentId] = useState(null);
  const [view, setView] = useState("dashboard");
  const [adminUnlocked, setAdminUnlocked] = useState(false);
  const [pinInput, setPinInput] = useState("");
  const [pinError, setPinError] = useState("");
  const [notif, setNotif] = useState(null);

  useEffect(() => { saveProjects(projects); }, [projects]);

  const notify = (msg, type = "success") => {
    setNotif({ msg, type });
    setTimeout(() => setNotif(null), 3000);
  };

  const updateProject = useCallback((id, fn) => {
    setProjects(prev => prev.map(p => p.id === id ? { ...p, ...fn(p) } : p));
  }, []);

  const handleLogin = () => {
    if (pinInput === ADMIN_PIN) { setAdminUnlocked(true); setPinInput(""); setPinError(""); }
    else setPinError("Incorrect PIN");
  };

  const currentProject = projects.find(p => p.id === currentId);

  if (view === "project" && currentProject) {
    return (
      <>
        <Notif n={notif} />
        <ProjectView
          project={currentProject}
          adminUnlocked={adminUnlocked}
          updateProject={(fn) => updateProject(currentId, fn)}
          onBack={() => setView("dashboard")}
          notify={notify}
        />
      </>
    );
  }

  return (
    <>
      <Notif n={notif} />
      <Dashboard
        projects={projects}
        adminUnlocked={adminUnlocked}
        onLogin={handleLogin}
        onLogout={() => { setAdminUnlocked(false); setPinInput(""); }}
        pinInput={pinInput}
        setPinInput={setPinInput}
        pinError={pinError}
        onOpenProject={(id) => { setCurrentId(id); setView("project"); }}
        onNewProject={() => {
          const p = initialProject();
          setProjects(prev => [...prev, p]);
          setCurrentId(p.id);
          setView("project");
        }}
        onDeleteProject={(id) => setProjects(prev => prev.filter(p => p.id !== id))}
      />
    </>
  );
}

const root = ReactDOM.createRoot(document.getElementById("root"));
root.render(React.createElement(App));
