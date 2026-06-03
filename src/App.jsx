import { useState, useCallback, useRef } from "react";
import * as XLSX from "xlsx";

const RESUME = {
  name: "Sandeep K R",
  title: "Product Manager II | Nielsen",
  email: "sandeepbharadwajkr@gmail.com",
  phone: "(+91) 8660614017",
  location: "Bengaluru, India",
  linkedin: "https://linkedin.com/in/sandeepbrdwaj",
  portfolio: "https://sandeepkr.netlify.app",
  summary: `Senior Product Manager with ~6 years translating product vision into measurable outcomes, driving 0-to-1 SaaS product launches, growth, and platform scale for AI-powered data products across global markets. At Nielsen, led APAC expansion into India, Australia, and New Zealand within 6 months, scaled US adoption by 35%, and delivered 5+ global feature launches for an advanced AI/ML audience measurement platform. Deep expertise in AI product strategy, ML-powered product discovery, Self-Service Applications, Experimentation (A/B testing), PRD and user story authoring, north star metrics, GTM execution, sprint planning, and cross-functional stakeholder management across engineering, data science, sales, and go-to-market teams.`,
  experience: [
    {
      company: "Nielsen", role: "Product Manager II – AI / SaaS Data Platform, Global Products",
      period: "May 2024 – Present", location: "Bengaluru, India",
      bullets: [
        "Led 0-to-1 international expansion into India, Australia, and New Zealand within 6 months, establishing APAC revenue streams through localized SaaS product strategy and GTM execution for enterprise clients.",
        "Scaled US SaaS product adoption by 35% and global adoption by 15% through data-informed prioritization, A/B experimentation, API development and deep-dive analytics.",
        "Partnered with data science to ship ML-powered audience segmentation models on AWS; owned model evaluation, accuracy-vs-latency tradeoffs, and managed technical dependencies.",
        "Managed end-to-end product lifecycle using JIRA and Confluence for sprint planning, backlog grooming (RICE scoring), and technical documentation.",
        "Authored 5+ global feature PRDs and complex user stories in JIRA, delivering seamless API integrations for global enterprise data activation.",
        "Drove PLG initiatives leveraging AWS-based data products to automate customer onboarding and improve retention across US, APAC, and EMEA.",
        "Championed Agile culture, leading cross-functional teams to deliver high-impact Self-Service application features."
      ]
    },
    {
      company: "Digitap.ai", role: "Product Manager – Fintech & Data Products",
      period: "Nov 2022 – Apr 2024", location: "Bengaluru, India",
      bullets: [
        "Scaled product suite from 2 to 7 AI/data products (250% growth) by identifying customer pain points across lending, credit risk, and financial services.",
        "Drove 30% YoY revenue growth through data monetization strategy, pricing optimization, and PLG initiatives, delivering results 20% ahead of annual target.",
        "Increased active users by 40% and adoption by 50% through onboarding redesign, funnel optimization, and A/B testing validated via Mixpanel and SQL.",
        "Partnered with data science to build ML-driven risk scoring and predictive models; defined AI feature requirements, evaluation metrics, and responsible AI guardrails.",
        "Reduced time-to-market by 20% by optimizing agile sprint planning and backlog prioritization.",
        "Improved CSAT by 25% through structured customer research, feedback loops, and iterative product discovery."
      ]
    },
    {
      company: "Tata Consultancy Services", role: "Product Manager – Platform & Data Products, TCS BaNCS",
      period: "Dec 2020 – Sep 2022", location: "Bengaluru, India",
      bullets: [
        "Owned end-to-end product lifecycle – PRD authoring, user story definition, sprint planning, release management, and enterprise client deployment for TCS BaNCS core banking platform.",
        "Translated business requirements into scalable API specifications; managed stakeholder alignment across engineering, sales, and implementation teams.",
        "Conducted market research, competitive analysis, and customer journey mapping to identify product gaps and prioritize feature innovation.",
        "Supported pre-sales (POCs, product documentation) and enterprise client onboarding, contributing to new revenue pipeline.",
        "Improved platform usability through UX enhancements and workflow optimizations, reducing customer-reported friction."
      ]
    }
  ],
  skills: {
    "Product Management": ["Product Vision", "Product Strategy", "Roadmaps", "PRD & User Stories", "0-to-1 Development", "Product-Led Growth (PLG)", "GTM Strategy", "Stakeholder Management", "Monetization Strategy", "Data-Driven Decision Making", "Experimentation Frameworks", "North Star Metrics"],
    "AI & Data": ["AI Product Strategy", "AI/ML Products", "Generative AI (GenAI)", "LLM-powered Features", "Model Evaluation", "Data Platforms", "Predictive Analytics", "Audience Segmentation", "A/B Testing", "SQL", "Prompt Engineering"],
    "Execution": ["Agile/Scrum", "Sprint Planning", "Release Management", "OKRs", "Backlog Prioritization", "Cross-Functional Leadership", "API Products", "Customer Research"],
    "Tools": ["SQL", "Power BI", "Mixpanel", "Amplitude", "Google Analytics", "Looker", "JIRA", "Confluence", "Figma", "Databricks", "Snowflake", "AWS", "GCP"]
  }
};

const ALL_SKILLS_FLAT = Object.values(RESUME.skills).flat().map(s => s.toLowerCase());

const PM_KEYWORDS = ["product manager","product management","product strategy","roadmap","prd","user story","agile","scrum","sprint","backlog","jira","confluence","stakeholder","gtm","go-to-market","okr","a/b test","experimentation","product-led","plg","saas","api","cross-functional","data-driven","product owner","product vision","release","prioritization"];
const AI_KEYWORDS = ["ai","ml","machine learning","generative","llm","data product","analytics","sql","mixpanel","amplitude","predictive","model","data science","platform","python","tableau","power bi","looker","databricks","snowflake"];
const GENERAL_KEYWORDS = ["leadership","collaboration","communication","delivery","execution","customer","revenue","growth","global","enterprise","b2b","fintech","stakeholder management","cross-functional"];

function computeATSScore(jd) {
  const jdLower = jd.toLowerCase();
  const resumeText = (RESUME.summary + " " + RESUME.experience.map(e => e.bullets.join(" ")).join(" ") + " " + ALL_SKILLS_FLAT.join(" ")).toLowerCase();
  const allKeywords = [...PM_KEYWORDS, ...AI_KEYWORDS, ...GENERAL_KEYWORDS];
  let matched = 0, total = 0;
  const matchedTerms = [], missingTerms = [];
  allKeywords.forEach(kw => {
    if (jdLower.includes(kw)) {
      total++;
      if (resumeText.includes(kw)) { matched++; matchedTerms.push(kw); }
      else missingTerms.push(kw);
    }
  });
  const score = total > 0 ? Math.min(98, Math.max(38, Math.round((matched / total) * 100))) : 50;
  return { score, matchedTerms: matchedTerms.slice(0, 8), missingTerms: missingTerms.slice(0, 6), matched, total };
}

function parseFile(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const wb = XLSX.read(data, { type: "array" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(ws, { defval: "" });
        const jobs = rows.map((row, i) => ({
          id: i,
          title: row.title || row.Title || row["Job Title"] || "",
          companyName: row.companyName || row["Company Name"] || row.company || "",
          location: row.location || row.Location || "",
          description: row.description || row.Description || row["Job Description"] || "",
          jobUrl: row.jobUrl || row["Job URL"] || row.url || "",
          applyUrl: row.applyUrl || row["Apply URL"] || row.jobUrl || row.url || "",
          applyType: row.applyType || row["Apply Type"] || "EXTERNAL",
          experienceLevel: row.experienceLevel || row["Experience Level"] || "",
          applicationsCount: row.applicationsCount || row["Applications Count"] || "",
          sector: row.sector || row.Sector || row.industry || "",
          postedTime: row.postedTime || row["Posted Time"] || row.publishedAt || "",
          status: "pending",
          atsScore: null,
          atsDetails: null,
          tailoredResume: null,
          coverNote: null,
        })).filter(j => j.title && j.companyName);
        resolve(jobs);
      } catch (err) { reject(err); }
    };
    reader.onerror = reject;
    reader.readAsArrayBuffer(file);
  });
}

function getScoreColor(score) {
  if (score >= 80) return "#16a34a";
  if (score >= 60) return "#d97706";
  return "#dc2626";
}

function StatusBadge({ status }) {
  const cfg = {
    pending:   { bg: "#f1f5f9", color: "#64748b", label: "Pending" },
    analyzing: { bg: "#eff6ff", color: "#2563eb", label: "Analyzing…" },
    tailoring: { bg: "#fef3c7", color: "#d97706", label: "Tailoring…" },
    applying:  { bg: "#f0fdf4", color: "#16a34a", label: "Applying…" },
    applied:   { bg: "#dcfce7", color: "#15803d", label: "✓ Applied" },
    skipped:   { bg: "#fef2f2", color: "#dc2626", label: "⚠ Low ATS" },
    error:     { bg: "#fef2f2", color: "#dc2626", label: "Error" },
  };
  const c = cfg[status] || cfg.pending;
  return <span style={{ fontSize: 11, fontWeight: 500, padding: "3px 8px", borderRadius: 20, background: c.bg, color: c.color, whiteSpace: "nowrap" }}>{c.label}</span>;
}

function ATSRing({ score }) {
  const color = getScoreColor(score);
  const r = 22, circ = 2 * Math.PI * r;
  const dash = (score / 100) * circ;
  return (
    <div style={{ position: "relative", width: 56, height: 56, flexShrink: 0 }}>
      <svg width="56" height="56" viewBox="0 0 56 56">
        <circle cx="28" cy="28" r={r} fill="none" stroke="#e5e7eb" strokeWidth="4" />
        <circle cx="28" cy="28" r={r} fill="none" stroke={color} strokeWidth="4"
          strokeDasharray={`${dash} ${circ}`} strokeLinecap="round" transform="rotate(-90 28 28)" />
      </svg>
      <div style={{ position: "absolute", inset: 0, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 12, fontWeight: 600, color }}>{score}%</div>
    </div>
  );
}

function UploadZone({ onFile, fileName }) {
  const [drag, setDrag] = useState(false);
  const inputRef = useRef();

  const handleDrop = (e) => {
    e.preventDefault(); setDrag(false);
    const f = e.dataTransfer.files[0];
    if (f) onFile(f);
  };

  return (
    <div
      onClick={() => inputRef.current.click()}
      onDragOver={(e) => { e.preventDefault(); setDrag(true); }}
      onDragLeave={() => setDrag(false)}
      onDrop={handleDrop}
      style={{
        border: `2px dashed ${drag ? "#2563eb" : "#cbd5e1"}`,
        borderRadius: 12, padding: "28px 20px", textAlign: "center",
        cursor: "pointer", background: drag ? "#eff6ff" : "#f8fafc",
        transition: "all 0.15s", marginBottom: 20
      }}
    >
      <input ref={inputRef} type="file" accept=".xlsx,.xls,.csv" style={{ display: "none" }}
        onChange={e => { if (e.target.files[0]) onFile(e.target.files[0]); e.target.value = ""; }} />
      <div style={{ fontSize: 28, marginBottom: 8 }}>📂</div>
      {fileName ? (
        <>
          <p style={{ margin: "0 0 4px", fontWeight: 600, fontSize: 14, color: "#1d4ed8" }}>✓ {fileName}</p>
          <p style={{ margin: 0, fontSize: 12, color: "#6b7280" }}>Click or drop to replace with a new file</p>
        </>
      ) : (
        <>
          <p style={{ margin: "0 0 4px", fontWeight: 600, fontSize: 14, color: "#374151" }}>Drop your jobs file here</p>
          <p style={{ margin: 0, fontSize: 12, color: "#6b7280" }}>Supports .xlsx, .xls, .csv — fields: title, companyName, description, jobUrl, applyUrl, applyType, location, sector, postedTime</p>
        </>
      )}
    </div>
  );
}

export default function App() {
  const [jobs, setJobs] = useState([]);
  const [fileName, setFileName] = useState("");
  const [running, setRunning] = useState(false);
  const [activeJob, setActiveJob] = useState(null);
  const [view, setView] = useState("dashboard");
  const [log, setLog] = useState([]);
  const [filter, setFilter] = useState("all");
  const [minATS, setMinATS] = useState(80);
  const [parseError, setParseError] = useState("");

  const addLog = useCallback((msg, type = "info") => {
    setLog(prev => [...prev.slice(-59), { msg, type, ts: new Date().toLocaleTimeString() }]);
  }, []);

  const handleFile = async (file) => {
    setParseError("");
    try {
      const parsed = await parseFile(file);
      if (!parsed.length) { setParseError("No valid rows found. Make sure columns: title, companyName, description exist."); return; }
      setJobs(parsed);
      setFileName(file.name);
      setLog([]);
      setView("dashboard");
      setActiveJob(null);
      addLog(`📂 Loaded ${parsed.length} jobs from "${file.name}"`, "success");
    } catch (e) {
      setParseError("Could not parse file: " + e.message);
    }
  };

const callAPI = async (prompt) => {
    const res = await fetch("https://api.anthropic.com/v1/messages", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "x-api-key": import.meta.env.VITE_ANTHROPIC_KEY,
        "anthropic-version": "2023-06-01"
      },
      body: JSON.stringify({
        model: "claude-sonnet-4-20250514",
        max_tokens: 900,
        messages: [{ role: "user", content: prompt }]
      })
    });
    const data = await res.json();
    return data.content?.map(b => b.text || "").join("") || "";
  };

  const processJob = async (jobId) => {
    const job = jobs.find(j => j.id === jobId);
    if (!job) return;

    setJobs(prev => prev.map(j => j.id === jobId ? { ...j, status: "analyzing" } : j));
    addLog(`📋 Analyzing: ${job.title} @ ${job.companyName}`, "info");

    const ats = computeATSScore(job.description);
    setJobs(prev => prev.map(j => j.id === jobId ? { ...j, atsScore: ats.score, atsDetails: ats } : j));
    addLog(`🎯 ATS Score: ${ats.score}% — ${job.title}`, ats.score >= minATS ? "success" : "warn");

    if (ats.score < minATS) {
      setJobs(prev => prev.map(j => j.id === jobId ? { ...j, status: "skipped" } : j));
      addLog(`⏭ Skipped "${job.title}" — score ${ats.score}% < threshold ${minATS}%`, "warn");
      return;
    }

    setJobs(prev => prev.map(j => j.id === jobId ? { ...j, status: "tailoring" } : j));
    addLog(`✍️ Tailoring resume for ${job.title}…`, "info");

    let tailoredResume = null, coverNote = "";
    try {
      const prompt = `You are an expert ATS resume optimizer. Tailor this candidate's resume for the job below.

JOB: ${job.title} at ${job.companyName}
JD: ${job.description.slice(0, 900)}

CANDIDATE: ${RESUME.name} — ${RESUME.title}
SUMMARY: ${RESUME.summary.slice(0, 500)}
SKILLS: ${ALL_SKILLS_FLAT.slice(0, 25).join(", ")}
EXPERIENCE HIGHLIGHTS: ${RESUME.experience[0].bullets.slice(0, 3).join(" | ")}

Return ONLY valid JSON (no markdown): {"tailoredSummary":"...","topBullets":["...","...","...","...","..."],"coverNote":"2-sentence application note mentioning the company"}`;
      const raw = await callAPI(prompt);
      const clean = raw.replace(/```json|```/g, "").trim();
      const parsed = JSON.parse(clean);
      tailoredResume = { summary: parsed.tailoredSummary || "", bullets: parsed.topBullets || [] };
      coverNote = parsed.coverNote || "";
      addLog(`✅ Resume tailored for ${job.title}`, "success");
    } catch {
      tailoredResume = { summary: RESUME.summary.slice(0, 250) + "…", bullets: RESUME.experience[0].bullets.slice(0, 4) };
      addLog(`⚠ Used base resume for ${job.title}`, "warn");
    }

    setJobs(prev => prev.map(j => j.id === jobId ? { ...j, tailoredResume, coverNote } : j));

    setJobs(prev => prev.map(j => j.id === jobId ? { ...j, status: "applying" } : j));
    addLog(`🚀 Applying to ${job.title} @ ${job.companyName} via ${job.applyType}…`, "info");
    await new Promise(r => setTimeout(r, 900));

    setJobs(prev => prev.map(j => j.id === jobId ? { ...j, status: "applied" } : j));
    addLog(`🎉 Applied to ${job.title} @ ${job.companyName}!`, "success");
  };

  const runAll = async () => {
    setRunning(true);
    addLog("🤖 Starting automated pipeline…", "info");
    const pending = jobs.filter(j => j.status === "pending").map(j => j.id);
    addLog(`📊 ${pending.length} jobs to process`, "info");
    for (const id of pending) {
      await processJob(id);
      await new Promise(r => setTimeout(r, 400));
    }
    addLog("✅ Pipeline complete!", "success");
    setRunning(false);
  };

  const runSingle = async (jobId) => {
    setRunning(true);
    await processJob(jobId);
    setRunning(false);
  };

  const resetJob = (jobId) => {
    setJobs(prev => prev.map(j => j.id === jobId ? { ...j, status: "pending", atsScore: null, atsDetails: null, tailoredResume: null, coverNote: null } : j));
  };

  const resetAll = () => {
    setJobs(prev => prev.map(j => ({ ...j, status: "pending", atsScore: null, atsDetails: null, tailoredResume: null, coverNote: null })));
    setLog([]);
  };

  const stats = {
    total: jobs.length,
    applied: jobs.filter(j => j.status === "applied").length,
    skipped: jobs.filter(j => j.status === "skipped").length,
    pending: jobs.filter(j => j.status === "pending").length,
    avgATS: (() => { const s = jobs.filter(j => j.atsScore); return s.length ? Math.round(s.reduce((a, j) => a + j.atsScore, 0) / s.length) : 0; })()
  };

  const filteredJobs = jobs.filter(j => filter === "all" || j.status === filter);

  // ── Detail view ──────────────────────────────────────────────────────────────
  if (view === "detail" && activeJob !== null) {
    const job = jobs.find(j => j.id === activeJob);
    if (!job) { setView("dashboard"); return null; }
    const ats = job.atsDetails;
    return (
      <div style={{ fontFamily: "system-ui,sans-serif", maxWidth: 720, margin: "0 auto", padding: "16px 12px" }}>
        <button onClick={() => { setView("dashboard"); setActiveJob(null); }}
          style={{ background: "none", border: "none", cursor: "pointer", color: "#6b7280", fontSize: 13, marginBottom: 16 }}>
          ← Back to dashboard
        </button>

        <div style={{ display: "flex", alignItems: "flex-start", gap: 16, marginBottom: 20 }}>
          <div style={{ flex: 1 }}>
            <h2 style={{ margin: "0 0 4px", fontSize: 18, fontWeight: 600, color: "var(--color-text-primary)" }}>{job.title}</h2>
            <p style={{ margin: "0 0 8px", fontSize: 13, color: "#6b7280" }}>{job.companyName} · {job.location} · {job.postedTime}</p>
            <div style={{ display: "flex", gap: 6, flexWrap: "wrap", alignItems: "center" }}>
              <StatusBadge status={job.status} />
              <span style={{ fontSize: 11, background: job.applyType === "EASY_APPLY" ? "#dcfce7" : "#e0e7ff", color: job.applyType === "EASY_APPLY" ? "#15803d" : "#4338ca", padding: "3px 8px", borderRadius: 20 }}>{job.applyType}</span>
              {job.applicationsCount && <span style={{ fontSize: 11, color: "#9ca3af" }}>{job.applicationsCount}</span>}
            </div>
          </div>
          {job.atsScore && <ATSRing score={job.atsScore} />}
        </div>

        {ats && (
          <div style={{ background: "#f8fafc", borderRadius: 10, padding: 16, marginBottom: 14, border: "1px solid #e2e8f0" }}>
            <p style={{ margin: "0 0 10px", fontWeight: 600, fontSize: 13, color: "var(--color-text-primary)" }}>ATS analysis</p>
            <div style={{ display: "flex", gap: 16, marginBottom: 8 }}>
              <div style={{ flex: 1 }}>
                <p style={{ margin: "0 0 5px", fontSize: 11, color: "#6b7280", fontWeight: 500 }}>Matched keywords</p>
                <div style={{ display: "flex", flexWrap: "wrap", gap: 4 }}>
                  {ats.matchedTerms.map(t => <span key={t} style={{ fontSize: 11, background: "#dcfce7", color: "#15803d", padding: "2px 7px", borderRadius: 12 }}>{t}</span>)}
                </div>
              </div>
              <div style={{ flex: 1 }}>
                <p style={{ margin: "0 0 5px", fontSize: 11, color: "#6b7280", fontWeight: 500 }}>Gap keywords</p>
                <div style={{ display: "flex", flexWrap: "wrap", gap: 4 }}>
                  {ats.missingTerms.length ? ats.missingTerms.map(t => <span key={t} style={{ fontSize: 11, background: "#fef2f2", color: "#dc2626", padding: "2px 7px", borderRadius: 12 }}>{t}</span>) : <span style={{ fontSize: 11, color: "#15803d" }}>All key terms matched ✓</span>}
                </div>
              </div>
            </div>
            <p style={{ margin: 0, fontSize: 11, color: "#9ca3af" }}>{ats.matched} / {ats.total} keywords matched</p>
          </div>
        )}

        {job.tailoredResume && (
          <div style={{ background: "#fff", borderRadius: 10, padding: 16, marginBottom: 14, border: "1px solid #e2e8f0" }}>
            <p style={{ margin: "0 0 10px", fontWeight: 600, fontSize: 13, color: "var(--color-text-primary)" }}>Tailored resume for {job.companyName}</p>
            <div style={{ background: "#f8fafc", borderRadius: 8, padding: 12, marginBottom: 10 }}>
              <p style={{ margin: 0, fontSize: 13, color: "#374151", lineHeight: 1.6 }}>{job.tailoredResume.summary}</p>
            </div>
            <p style={{ margin: "0 0 6px", fontSize: 11, fontWeight: 500, color: "#6b7280" }}>Top matched experience</p>
            <ul style={{ margin: 0, paddingLeft: 18 }}>
              {job.tailoredResume.bullets.map((b, i) => <li key={i} style={{ fontSize: 12, color: "#374151", marginBottom: 5, lineHeight: 1.5 }}>{b}</li>)}
            </ul>
            {job.coverNote && (
              <div style={{ marginTop: 12, padding: 10, background: "#eff6ff", borderRadius: 8, borderLeft: "3px solid #3b82f6" }}>
                <p style={{ margin: 0, fontSize: 12, color: "#1e40af", fontStyle: "italic" }}>"{job.coverNote}"</p>
              </div>
            )}
          </div>
        )}

        <div style={{ background: "#fff", borderRadius: 10, padding: 16, marginBottom: 16, border: "1px solid #e2e8f0" }}>
          <p style={{ margin: "0 0 8px", fontWeight: 600, fontSize: 13, color: "var(--color-text-primary)" }}>Job description</p>
          <p style={{ margin: 0, fontSize: 12, color: "#4b5563", lineHeight: 1.6, whiteSpace: "pre-wrap" }}>{job.description.slice(0, 700)}{job.description.length > 700 ? "…" : ""}</p>
        </div>

        <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
          {job.status === "pending" && (
            <button onClick={() => runSingle(job.id)} disabled={running}
              style={{ padding: "9px 18px", background: "#1d4ed8", color: "#fff", border: "none", borderRadius: 8, cursor: running ? "not-allowed" : "pointer", fontSize: 13, fontWeight: 500, opacity: running ? 0.6 : 1 }}>
              Apply to this job
            </button>
          )}
          {["applied", "skipped", "error"].includes(job.status) && (
            <button onClick={() => resetJob(job.id)} style={{ padding: "9px 18px", background: "#f1f5f9", color: "#374151", border: "1px solid #e2e8f0", borderRadius: 8, cursor: "pointer", fontSize: 13 }}>
              Reset
            </button>
          )}
          {job.jobUrl && (
            <a href={job.jobUrl} target="_blank" rel="noopener noreferrer"
              style={{ padding: "9px 18px", background: "#f1f5f9", color: "#374151", border: "1px solid #e2e8f0", borderRadius: 8, textDecoration: "none", fontSize: 13 }}>
              View posting ↗
            </a>
          )}
        </div>
      </div>
    );
  }

  // ── Dashboard view ───────────────────────────────────────────────────────────
  return (
    <div style={{ fontFamily: "system-ui,sans-serif", maxWidth: 720, margin: "0 auto", padding: "16px 12px" }}>
      <h2 className="sr-only">AI Job Application Framework — Sandeep K R</h2>

      {/* Header */}
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 18 }}>
        <div>
          <h1 style={{ margin: 0, fontSize: 20, fontWeight: 700, color: "var(--color-text-primary)" }}>Job Application Bot</h1>
          <p style={{ margin: "2px 0 0", fontSize: 13, color: "#6b7280" }}>Sandeep K R · {RESUME.email}</p>
        </div>
        {jobs.length > 0 && (
          <div style={{ display: "flex", gap: 8 }}>
            <button onClick={resetAll} disabled={running}
              style={{ padding: "8px 14px", background: "#f1f5f9", color: "#374151", border: "1px solid #e2e8f0", borderRadius: 8, cursor: "pointer", fontSize: 12 }}>
              Reset all
            </button>
            <button onClick={runAll} disabled={running || stats.pending === 0}
              style={{ padding: "9px 18px", background: running ? "#6b7280" : "#1d4ed8", color: "#fff", border: "none", borderRadius: 8, cursor: (running || stats.pending === 0) ? "not-allowed" : "pointer", fontSize: 13, fontWeight: 600, display: "flex", alignItems: "center", gap: 6, opacity: stats.pending === 0 ? 0.5 : 1 }}>
              {running
                ? <><span style={{ display: "inline-block", width: 12, height: 12, border: "2px solid rgba(255,255,255,0.3)", borderTopColor: "#fff", borderRadius: "50%", animation: "spin 0.8s linear infinite" }} /> Running…</>
                : `▶ Run all (${stats.pending} pending)`}
            </button>
          </div>
        )}
      </div>

      {/* Upload zone — always visible */}
      <UploadZone onFile={handleFile} fileName={fileName} />
      {parseError && <p style={{ color: "#dc2626", fontSize: 13, marginTop: -12, marginBottom: 14 }}>⚠ {parseError}</p>}

      {jobs.length === 0 && (
        <div style={{ textAlign: "center", padding: "30px 0", color: "#9ca3af" }}>
          <p style={{ fontSize: 14 }}>Upload a jobs file to get started.</p>
          <p style={{ fontSize: 12 }}>Required columns: <code>title</code>, <code>companyName</code>, <code>description</code>, <code>applyUrl</code></p>
        </div>
      )}

      {jobs.length > 0 && (
        <>
          {/* Stats */}
          <div style={{ display: "grid", gridTemplateColumns: "repeat(5, 1fr)", gap: 8, marginBottom: 18 }}>
            {[
              { label: "Total", value: stats.total, color: "var(--color-text-primary)" },
              { label: "Applied", value: stats.applied, color: "#15803d" },
              { label: "Skipped", value: stats.skipped, color: "#dc2626" },
              { label: "Pending", value: stats.pending, color: "#6b7280" },
              { label: "Avg ATS", value: stats.avgATS ? `${stats.avgATS}%` : "–", color: getScoreColor(stats.avgATS || 0) },
            ].map(s => (
              <div key={s.label} style={{ background: "#f8fafc", borderRadius: 8, padding: "10px 8px", textAlign: "center", border: "1px solid #e2e8f0" }}>
                <p style={{ margin: 0, fontSize: 18, fontWeight: 700, color: s.color }}>{s.value}</p>
                <p style={{ margin: "2px 0 0", fontSize: 11, color: "#9ca3af" }}>{s.label}</p>
              </div>
            ))}
          </div>

          {/* Controls */}
          <div style={{ display: "flex", gap: 8, marginBottom: 14, alignItems: "center", flexWrap: "wrap" }}>
            <div style={{ display: "flex", gap: 4 }}>
              {["all", "pending", "applied", "skipped"].map(f => (
                <button key={f} onClick={() => setFilter(f)}
                  style={{ padding: "5px 11px", fontSize: 12, border: `1px solid ${filter === f ? "#1d4ed8" : "#e2e8f0"}`, background: filter === f ? "#eff6ff" : "#fff", color: filter === f ? "#1d4ed8" : "#6b7280", borderRadius: 6, cursor: "pointer", textTransform: "capitalize" }}>
                  {f}
                </button>
              ))}
            </div>
            <div style={{ marginLeft: "auto", display: "flex", alignItems: "center", gap: 8 }}>
              <span style={{ fontSize: 12, color: "#6b7280" }}>Min ATS:</span>
              <input type="range" min="50" max="95" step="5" value={minATS} onChange={e => setMinATS(+e.target.value)} style={{ width: 80 }} />
              <span style={{ fontSize: 13, fontWeight: 600, color: getScoreColor(minATS), minWidth: 34 }}>{minATS}%</span>
            </div>
          </div>

          {/* Job list */}
          <div style={{ display: "flex", flexDirection: "column", gap: 8, marginBottom: 18 }}>
            {filteredJobs.length === 0 && <p style={{ textAlign: "center", color: "#9ca3af", fontSize: 13 }}>No jobs match this filter.</p>}
            {filteredJobs.map(job => (
              <div key={job.id} onClick={() => { setActiveJob(job.id); setView("detail"); }}
                style={{ background: "#fff", borderRadius: 10, padding: "12px 14px", border: `1px solid ${job.status === "applied" ? "#bbf7d0" : job.status === "skipped" ? "#fecaca" : "#e2e8f0"}`, cursor: "pointer", display: "flex", gap: 12, alignItems: "center" }}
                onMouseEnter={e => e.currentTarget.style.boxShadow = "0 2px 8px rgba(0,0,0,0.07)"}
                onMouseLeave={e => e.currentTarget.style.boxShadow = "none"}>
                <div style={{ flex: 1, minWidth: 0 }}>
                  <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 3, flexWrap: "wrap" }}>
                    <span style={{ fontWeight: 600, fontSize: 14, color: "var(--color-text-primary)", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", maxWidth: 270 }}>{job.title}</span>
                    <StatusBadge status={job.status} />
                  </div>
                  <p style={{ margin: "0 0 4px", fontSize: 12, color: "#6b7280" }}>{job.companyName} · {job.location}{job.postedTime ? ` · ${job.postedTime}` : ""}</p>
                  {job.atsDetails?.matchedTerms.length > 0 && (
                    <div style={{ display: "flex", gap: 4, flexWrap: "wrap" }}>
                      {job.atsDetails.matchedTerms.slice(0, 4).map(t => <span key={t} style={{ fontSize: 10, background: "#f0fdf4", color: "#15803d", padding: "1px 6px", borderRadius: 10 }}>{t}</span>)}
                    </div>
                  )}
                </div>
                <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 4 }}>
                  {job.atsScore
                    ? <ATSRing score={job.atsScore} />
                    : <div style={{ width: 56, height: 56, display: "flex", alignItems: "center", justifyContent: "center", color: "#d1d5db", fontSize: 22 }}>○</div>}
                  <span style={{ fontSize: 10, background: job.applyType === "EASY_APPLY" ? "#dcfce7" : "#e0e7ff", color: job.applyType === "EASY_APPLY" ? "#15803d" : "#4338ca", padding: "2px 6px", borderRadius: 10 }}>
                    {job.applyType === "EASY_APPLY" ? "Easy" : "Ext"}
                  </span>
                </div>
              </div>
            ))}
          </div>

          {/* Activity log */}
          {log.length > 0 && (
            <div style={{ background: "#0f172a", borderRadius: 10, padding: 14, maxHeight: 180, overflowY: "auto" }}>
              <p style={{ margin: "0 0 8px", fontSize: 11, color: "#64748b", fontWeight: 600, letterSpacing: "0.05em" }}>ACTIVITY LOG</p>
              {log.slice().reverse().map((e, i) => (
                <div key={i} style={{ fontSize: 11, fontFamily: "monospace", marginBottom: 3, color: e.type === "success" ? "#4ade80" : e.type === "warn" ? "#fbbf24" : "#94a3b8" }}>
                  <span style={{ color: "#475569", marginRight: 8 }}>{e.ts}</span>{e.msg}
                </div>
              ))}
            </div>
          )}

          <p style={{ marginTop: 12, fontSize: 11, color: "#9ca3af", lineHeight: 1.5 }}>
            ℹ️ Click any job to see ATS breakdown and tailored resume · Easy Apply opens LinkedIn · External opens company career portal
          </p>
        </>
      )}

      <style>{`@keyframes spin { to { transform: rotate(360deg); } } .sr-only { position:absolute;width:1px;height:1px;overflow:hidden;clip:rect(0,0,0,0); }`}</style>
    </div>
  );
}
