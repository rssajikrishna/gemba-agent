import { useState, useRef, useEffect } from "react";
import "./App.css";

const API = "http://localhost:8000/api";

function CatBadge({ cat }) {
  const map = {
    Critical: { bg: "#fee2e2", color: "#991b1b", border: "#fca5a5" },
    Moderate: { bg: "#fef3c7", color: "#92400e", border: "#fcd34d" },
    General:  { bg: "#d1fae5", color: "#065f46", border: "#6ee7b7" },
  };
  const s = map[cat] || map.General;
  return <span style={{ fontSize:10, padding:"2px 8px", borderRadius:99, background:s.bg, color:s.color, border:`1px solid ${s.border}`, fontWeight:700 }}>{cat}</span>;
}

function StatusBadge({ status }) {
  const ok = status === "Completed";
  return <span style={{ fontSize:10, padding:"2px 8px", borderRadius:99, background: ok?"#d1fae5":"#fee2e2", color: ok?"#065f46":"#991b1b", border:`1px solid ${ok?"#6ee7b7":"#fca5a5"}`, fontWeight:700 }}>{status||"—"}</span>;
}

function DropZone({ onFile, file }) {
  const [drag, setDrag] = useState(false);
  const ref = useRef();
  const handle = (f) => {
    if (f && (f.name.endsWith(".xlsx") || f.name.endsWith(".xls"))) onFile(f);
    else alert("Please upload an Excel file (.xlsx or .xls)");
  };
  return (
    <div onClick={() => ref.current.click()}
      onDragOver={e=>{e.preventDefault();setDrag(true);}}
      onDragLeave={()=>setDrag(false)}
      onDrop={e=>{e.preventDefault();setDrag(false);handle(e.dataTransfer.files[0]);}}
      style={{ border:`2px dashed ${drag?"#2563eb":file?"#10b981":"#cbd5e1"}`, borderRadius:12, padding:"32px 20px", textAlign:"center", cursor:"pointer", background:drag?"#eff6ff":file?"#f0fdf4":"#f8fafc", transition:"all 0.2s" }}>
      <input ref={ref} type="file" accept=".xlsx,.xls" style={{display:"none"}} onChange={e=>handle(e.target.files[0])} />
      <div style={{fontSize:36,marginBottom:8}}>{file?"✅":"📊"}</div>
      {file ? (
        <>
          <div style={{fontWeight:700,color:"#059669",fontSize:14}}>{file.name}</div>
          <div style={{color:"#6b7280",fontSize:12,marginTop:4}}>{(file.size/1024).toFixed(1)} KB · Click to change</div>
        </>
      ) : (
        <>
          <div style={{fontWeight:600,color:"#374151",fontSize:14}}>Drop your Excel file here</div>
          <div style={{color:"#9ca3af",fontSize:12,marginTop:4}}>or click to browse · .xlsx / .xls</div>
        </>
      )}
    </div>
  );
}

export default function App() {
  const [tab, setTab] = useState("score");
  const [file, setFile] = useState(null);
  const [preview, setPreview] = useState(null);
  const [loading, setLoading] = useState(false);
  const [loadingMsg, setLoadingMsg] = useState("");
  const [error, setError] = useState("");
  const [obsPreview, setObsPreview] = useState(null);
  const [apiStatus, setApiStatus] = useState(null);
  const [filterCat, setFilterCat] = useState("All");

  useEffect(() => {
    fetch(`${API}/health`).then(r=>r.json()).then(d=>setApiStatus(d)).catch(()=>setApiStatus({status:"error",api_key_set:false}));
  }, []);

  const handleFilePick = async (f) => {
    setFile(f); setPreview(null); setObsPreview(null); setError("");
    setLoading(true); setLoadingMsg("Reading Excel structure…");
    try {
      const fd = new FormData(); fd.append("file", f);
      const r = await fetch(`${API}/preview`,{method:"POST",body:fd});
      const d = await r.json();
      if (d.error) throw new Error(d.error);
      setPreview(d);
    } catch(e) { setError(e.message); }
    setLoading(false); setLoadingMsg("");
  };

  const processScores = async () => {
    if (!file) return;
    setLoading(true); setError(""); setLoadingMsg("AI is analysing each row and filling KPI columns… This may take a minute.");
    try {
      const fd = new FormData(); fd.append("file", file);
      const r = await fetch(`${API}/process-scores`,{method:"POST",body:fd});
      if (!r.ok) { const d=await r.json(); throw new Error(d.error||"Processing failed"); }
      const blob = await r.blob();
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a"); a.href=url; a.download="GEMBA_Scored.xlsx"; a.click();
      URL.revokeObjectURL(url);
    } catch(e) { setError(e.message); }
    setLoading(false); setLoadingMsg("");
  };

  const previewObservations = async () => {
    if (!file) return;
    setLoading(true); setError(""); setObsPreview(null);
    setLoadingMsg("AI is extracting and classifying observations…");
    try {
      const fd = new FormData(); fd.append("file", file);
      const r = await fetch(`${API}/preview-observations`,{method:"POST",body:fd});
      const d = await r.json();
      if (d.error) throw new Error(d.error);
      setObsPreview(d);
    } catch(e) { setError(e.message); }
    setLoading(false); setLoadingMsg("");
  };

  const downloadObservations = async () => {
    if (!file) return;
    setLoading(true); setError(""); setLoadingMsg("Generating segregated observations Excel…");
    try {
      const fd = new FormData(); fd.append("file", file);
      const r = await fetch(`${API}/process-observations`,{method:"POST",body:fd});
      if (!r.ok) { const d=await r.json(); throw new Error(d.error||"Failed"); }
      const blob = await r.blob();
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a"); a.href=url; a.download="GEMBA_Observations.xlsx"; a.click();
      URL.revokeObjectURL(url);
    } catch(e) { setError(e.message); }
    setLoading(false); setLoadingMsg("");
  };

  const filteredObs = obsPreview?.records?.filter(r=>filterCat==="All"||r.category===filterCat)||[];
  const catCount = obsPreview?.records?.reduce((a,r)=>{a[r.category]=(a[r.category]||0)+1;return a;},{})||{};

  const S = {
    card:{ background:"#fff", borderRadius:14, boxShadow:"0 1px 4px rgba(0,0,0,0.06)", border:"1px solid #e2e8f0", padding:24, marginBottom:20 },
    cardTitle:{ fontSize:11, fontWeight:700, textTransform:"uppercase", letterSpacing:"1px", color:"#94a3b8", marginBottom:16 },
    btn:(bg="#2563eb",off=false)=>({ background:off?"#e2e8f0":bg, color:off?"#94a3b8":"#fff", border:"none", borderRadius:8, padding:"10px 22px", fontWeight:600, fontSize:13, cursor:off?"not-allowed":"pointer" }),
    th:{ textAlign:"left", fontSize:11, fontWeight:700, color:"#64748b", padding:"10px 12px", background:"#f8fafc", borderBottom:"1px solid #e2e8f0", textTransform:"uppercase", letterSpacing:"0.5px", whiteSpace:"nowrap" },
    td:{ padding:"10px 12px", fontSize:12, borderBottom:"1px solid #f1f5f9", verticalAlign:"top", lineHeight:1.5 },
  };

  return (
    <div style={{minHeight:"100vh",background:"#f1f5f9",fontFamily:"'Segoe UI',system-ui,sans-serif"}}>
      {loading && (
        <div style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.45)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:1000}}>
          <div style={{background:"#fff",borderRadius:16,padding:"36px 44px",textAlign:"center",boxShadow:"0 20px 40px rgba(0,0,0,0.2)",maxWidth:380}}>
            <div style={{fontSize:44,marginBottom:14}}>🤖</div>
            <div style={{fontWeight:800,fontSize:17,color:"#1e3a5f",marginBottom:8}}>AI Agent Running</div>
            <div style={{fontSize:13,color:"#64748b",lineHeight:1.7}}>{loadingMsg}</div>
            <div style={{marginTop:20,background:"#e2e8f0",borderRadius:99,height:5,overflow:"hidden"}}>
              <div style={{height:"100%",background:"#2563eb",borderRadius:99,animation:"slide 1.8s ease-in-out infinite"}}/>
            </div>
          </div>
        </div>
      )}

      {/* Header */}
      <div style={{background:"linear-gradient(135deg,#1e3a5f 0%,#0f2744 100%)",padding:"0 32px",display:"flex",alignItems:"center",justifyContent:"space-between",height:62,boxShadow:"0 2px 8px rgba(0,0,0,0.18)"}}>
        <div style={{color:"#fff",fontWeight:800,fontSize:19,letterSpacing:"-0.3px"}}>
          GEMBA<span style={{color:"#38bdf8"}}>Walk</span>
          <span style={{fontWeight:300,fontSize:13,marginLeft:10,color:"#94a3b8"}}>AI Agent</span>
        </div>
        <div style={{display:"flex",alignItems:"center",gap:14}}>
          {apiStatus && (
            <span style={{fontSize:11,color:"#94a3b8"}}>
              <span style={{width:8,height:8,borderRadius:"50%",background:apiStatus.api_key_set?"#4ade80":"#f87171",display:"inline-block",marginRight:6}}/>
              {apiStatus.api_key_set?"Gemini Connected":"API Key Not Set"}
            </span>
          )}
          <span style={{fontSize:11,color:"#475569",background:"#0f2744",padding:"4px 12px",borderRadius:6}}>Gemini 1.5 Flash</span>
        </div>
      </div>

      <div style={{maxWidth:1100,margin:"0 auto",padding:"28px 20px"}}>

        {error && (
          <div style={{padding:"12px 16px",borderRadius:8,marginBottom:16,fontSize:13,background:"#fef2f2",color:"#991b1b",border:"1px solid #fecaca"}}>
            ⚠ {error}
            <button onClick={()=>setError("")} style={{float:"right",background:"none",border:"none",cursor:"pointer",color:"#991b1b",fontWeight:700}}>✕</button>
          </div>
        )}

        {apiStatus && !apiStatus.api_key_set && (
          <div style={{padding:"12px 16px",borderRadius:8,marginBottom:16,fontSize:13,background:"#eff6ff",color:"#1e40af",border:"1px solid #bfdbfe"}}>
            ℹ Set your <strong>GEMINI_API_KEY</strong> in <code>backend/.env</code> then restart the server.
          </div>
        )}

        {/* Upload card */}
        <div style={S.card}>
          <div style={S.cardTitle}>Upload GEMBA Walk Excel File</div>
          <DropZone onFile={handleFilePick} file={file} />

          {preview && (
            <div style={{marginTop:16,display:"grid",gridTemplateColumns:"repeat(4,1fr)",gap:12}}>
              {[
                {label:"Total Rows",val:preview.rowCount,icon:"📋"},
                {label:"Columns Found",val:preview.headers.filter(Boolean).length,icon:"📊"},
                {label:"KPI Cols Missing",val:preview.missingKPI.length,icon:"🟡"},
                {label:"KPI Cols Existing",val:preview.existingKPI.length,icon:"✅"},
              ].map(s=>(
                <div key={s.label} style={{background:"#f8fafc",borderRadius:10,padding:"12px 14px",border:"1px solid #e2e8f0"}}>
                  <div style={{fontSize:20}}>{s.icon}</div>
                  <div style={{fontSize:22,fontWeight:800,color:"#1e3a5f",marginTop:4}}>{s.val}</div>
                  <div style={{fontSize:10,color:"#94a3b8",textTransform:"uppercase",letterSpacing:"0.5px"}}>{s.label}</div>
                </div>
              ))}
            </div>
          )}

          {preview?.sample?.length>0 && (
            <div style={{marginTop:16}}>
              <div style={{fontSize:11,fontWeight:700,color:"#94a3b8",textTransform:"uppercase",letterSpacing:"0.5px",marginBottom:8}}>Preview (first 5 rows)</div>
              <div style={{overflowX:"auto",borderRadius:8,border:"1px solid #e2e8f0"}}>
                <table style={{width:"100%",borderCollapse:"collapse"}}>
                  <thead><tr>{["Ref Code","Area","GEMBA Notes Preview","Status"].map(h=><th key={h} style={S.th}>{h}</th>)}</tr></thead>
                  <tbody>
                    {preview.sample.map((r,i)=>(
                      <tr key={i}>
                        <td style={{...S.td,color:"#2563eb",fontWeight:700}}>{r.refCode}</td>
                        <td style={{...S.td,maxWidth:180}}>{r.title}</td>
                        <td style={{...S.td,color:"#64748b",maxWidth:300}}>{r.remarks}</td>
                        <td style={S.td}><StatusBadge status={r.status}/></td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {preview?.missingKPI?.length>0 && (
            <div style={{marginTop:14,padding:"12px 14px",background:"#fffbeb",borderRadius:8,border:"1px solid #fcd34d"}}>
              <div style={{fontWeight:700,color:"#92400e",fontSize:12,marginBottom:6}}>🟡 These KPI columns will be added to your Excel:</div>
              <div style={{display:"flex",gap:8,flexWrap:"wrap"}}>
                {preview.missingKPI.map(k=>(
                  <span key={k} style={{fontSize:11,padding:"3px 10px",borderRadius:6,background:"#fef3c7",color:"#92400e",border:"1px solid #fcd34d",fontWeight:600}}>+ {k}</span>
                ))}
              </div>
            </div>
          )}
        </div>

        {/* Tabs */}
        <div style={{display:"flex",gap:0,background:"#e2e8f0",borderRadius:10,padding:4,marginBottom:24,width:"fit-content"}}>
          {[["score","📊  Fill KPI Score Columns"],["observe","🔍  Segregate Observations"]].map(([id,label])=>(
            <button key={id} onClick={()=>setTab(id)} style={{padding:"9px 24px",borderRadius:8,border:"none",cursor:"pointer",fontWeight:600,fontSize:13,transition:"all 0.15s",background:tab===id?"#fff":"transparent",color:tab===id?"#1e3a5f":"#64748b",boxShadow:tab===id?"0 1px 4px rgba(0,0,0,0.1)":"none"}}>{label}</button>
          ))}
        </div>

        {/* SCORE TAB */}
        {tab==="score" && (
          <div style={S.card}>
            <div style={S.cardTitle}>KPI Auto-Scoring — AI reads Title + Remarks/Details and fills all columns</div>
            <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:12,marginBottom:22}}>
              {[
                {name:"Observation Effectiveness",type:"Score 1–10",desc:"Depth & quality — specific facts, named persons, measurements"},
                {name:"Employee Interacted",type:"Score 1–10",desc:"Employee engagement quality — named staff, specific feedback"},
                {name:"Focus on Continuous Improvement",type:"Score 1–10",desc:"CI focus — clear improvement action with ownership & timeline"},
                {name:"Observation Outcome",type:"Text",desc:"Key finding: Safety risk / Process deviation / No Observation…"},
                {name:"Optimized Resolution",type:"Yes / No / Partial",desc:"Can this finding be replicated or applied across departments?"},
                {name:"Follow Up Required",type:"Yes / No / Nill",desc:"Is further follow-up action needed based on current status?"},
                {name:"Intervention Source",type:"Text",desc:"GEMBA Walk / Audit Finding / Routine Check / Employee Report"},
              ].map(k=>(
                <div key={k.name} style={{padding:"11px 14px",background:"#f8fafc",borderRadius:8,border:"1px solid #e2e8f0",borderLeft:"3px solid #fbbf24"}}>
                  <div style={{fontWeight:700,fontSize:12,color:"#1e3a5f",marginBottom:3}}>
                    {k.name}
                    <span style={{marginLeft:8,fontSize:10,color:"#94a3b8",background:"#e2e8f0",padding:"1px 6px",borderRadius:4}}>{k.type}</span>
                  </div>
                  <div style={{fontSize:11,color:"#64748b"}}>{k.desc}</div>
                </div>
              ))}
            </div>
            <button style={S.btn("#1e3a5f",!file||loading)} disabled={!file||loading} onClick={processScores}>
              🤖 Run AI Scoring &amp; Download Excel
            </button>
            {!file&&<span style={{marginLeft:12,fontSize:12,color:"#94a3b8"}}>Upload a file first</span>}
          </div>
        )}

        {/* OBSERVE TAB */}
        {tab==="observe" && (
          <div style={S.card}>
            <div style={S.cardTitle}>Observation Segregation — each issue extracted as a separate row</div>
            <p style={{color:"#64748b",fontSize:13,lineHeight:1.7,marginBottom:16}}>
              AI extracts individual observations from Remarks/Details, classifies each as <strong>Critical / Moderate / General</strong>,
              and generates a new Excel sheet. Only rows where <strong>Intervention ≠ Nill/No/None</strong> are processed.
              Good points are excluded — only issues/deviations appear.
            </p>

            <div style={{padding:"12px 14px",background:"#f0f9ff",borderRadius:8,border:"1px solid #bae6fd",marginBottom:20}}>
              <div style={{fontWeight:700,color:"#0369a1",fontSize:12,marginBottom:8}}>📋 Output Excel columns:</div>
              <div style={{display:"flex",flexWrap:"wrap",gap:6}}>
                {["Ref Code","Title","Line Time","Initial Line Time","Owner","Status","Updates","By","Date Created","Extracted Observation","Category","Suggested Action"].map(c=>(
                  <span key={c} style={{fontSize:11,padding:"3px 10px",borderRadius:6,background:["Extracted Observation","Category"].includes(c)?"#dbeafe":"#f1f5f9",color:["Extracted Observation","Category"].includes(c)?"#1e40af":"#475569",border:"1px solid #e2e8f0",fontWeight:c==="Category"?700:500}}>{c}</span>
                ))}
              </div>
            </div>

            <div style={{display:"flex",gap:12,marginBottom:20}}>
              <button style={S.btn("#2563eb",!file||loading)} disabled={!file||loading} onClick={previewObservations}>👁 Preview Observations</button>
              {obsPreview&&<button style={S.btn("#059669",loading)} disabled={loading} onClick={downloadObservations}>⬇ Download Excel</button>}
            </div>

            {obsPreview&&(
              <>
                <div style={{display:"flex",gap:12,marginBottom:16,flexWrap:"wrap"}}>
                  {[
                    {label:"Total",val:obsPreview.total,c:"#2563eb"},
                    {label:"Rows Skipped",val:obsPreview.skipped,c:"#94a3b8"},
                    {label:"Critical",val:catCount.Critical||0,c:"#dc2626"},
                    {label:"Moderate",val:catCount.Moderate||0,c:"#d97706"},
                    {label:"General",val:catCount.General||0,c:"#059669"},
                  ].map(s=>(
                    <div key={s.label} style={{background:"#f8fafc",borderRadius:10,padding:"10px 14px",border:`1px solid ${s.c}33`,borderLeft:`3px solid ${s.c}`}}>
                      <div style={{fontSize:20,fontWeight:800,color:s.c}}>{s.val}</div>
                      <div style={{fontSize:10,color:"#94a3b8",marginTop:2}}>{s.label}</div>
                    </div>
                  ))}
                </div>

                <div style={{display:"flex",gap:8,marginBottom:12}}>
                  {["All","Critical","Moderate","General"].map(c=>(
                    <button key={c} onClick={()=>setFilterCat(c)} style={{padding:"5px 14px",borderRadius:6,border:"1px solid #e2e8f0",background:filterCat===c?"#1e3a5f":"#f8fafc",color:filterCat===c?"#fff":"#64748b",fontWeight:600,fontSize:12,cursor:"pointer"}}>{c}</button>
                  ))}
                </div>

                <div style={{overflowX:"auto",borderRadius:10,border:"1px solid #e2e8f0"}}>
                  <table style={{width:"100%",borderCollapse:"collapse"}}>
                    <thead><tr>{["Ref Code","Title","Owner","Status","Category","Extracted Observation","Suggested Action"].map(h=><th key={h} style={S.th}>{h}</th>)}</tr></thead>
                    <tbody>
                      {filteredObs.length===0?(
                        <tr><td colSpan={7} style={{...S.td,textAlign:"center",color:"#94a3b8",padding:32}}>No observations for this filter</td></tr>
                      ):filteredObs.map((r,i)=>(
                        <tr key={i} style={{background:i%2===0?"#fff":"#f8fafc"}}
                          onMouseEnter={e=>e.currentTarget.style.background="#eff6ff"}
                          onMouseLeave={e=>e.currentTarget.style.background=i%2===0?"#fff":"#f8fafc"}>
                          <td style={{...S.td,color:"#2563eb",fontWeight:700,whiteSpace:"nowrap"}}>{r.refCode}</td>
                          <td style={{...S.td,maxWidth:160}}>{r.title}</td>
                          <td style={{...S.td,whiteSpace:"nowrap"}}>{r.owner}</td>
                          <td style={S.td}><StatusBadge status={r.status}/></td>
                          <td style={S.td}><CatBadge cat={r.category}/></td>
                          <td style={{...S.td,maxWidth:300,lineHeight:1.6}}>{r.observation}</td>
                          <td style={{...S.td,color:"#059669",maxWidth:240,lineHeight:1.6}}>{r.suggestedAction}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
                {obsPreview.total>50&&<div style={{fontSize:11,color:"#94a3b8",marginTop:8,textAlign:"center"}}>Showing first 50 of {obsPreview.total} — download Excel for complete data</div>}
              </>
            )}
          </div>
        )}
      </div>
      <style>{`@keyframes slide{0%{width:0%}50%{width:70%}100%{width:100%}}`}</style>
    </div>
  );
}