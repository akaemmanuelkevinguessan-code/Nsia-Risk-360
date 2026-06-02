// src/pages/index.jsx  — NSIA Risk 360 · Page principale
import { useState, useEffect, useRef, useCallback } from "react";
import * as XLSX from "xlsx";

// ─── Config Supabase (remplacer par vos vraies variables) ─────────────────────
const SUPABASE_URL = process.env.NEXT_PUBLIC_SUPABASE_URL || "";
const SUPABASE_KEY = process.env.NEXT_PUBLIC_SUPABASE_ANON_KEY || "";

async function sb(path, opts = {}) {
  const res = await fetch(`${SUPABASE_URL}/rest/v1/${path}`, {
    headers: {
      apikey: SUPABASE_KEY,
      Authorization: `Bearer ${SUPABASE_KEY}`,
      "Content-Type": "application/json",
      Prefer: "return=representation",
      ...opts.headers,
    },
    ...opts,
  });
  if (!res.ok) {
    const err = await res.text();
    throw new Error(err);
  }
  return res.status === 204 ? null : res.json();
}

// ─── Helpers ──────────────────────────────────────────────────────────────────
const TODAY = new Date();
TODAY.setHours(0,0,0,0);

function daysUntil(dateStr) {
  if (!dateStr) return null;
  const d = new Date(dateStr);
  return Math.round((d - TODAY) / 86400000);
}

function niveauColor(n) {
  return { Critique:"#dc2626", Élevé:"#d97706", Modéré:"#2563eb", Faible:"#16a34a" }[n] || "#64748b";
}
function niveauBg(n) {
  return { Critique:"#fef2f2", Élevé:"#fefce8", Modéré:"#eff6ff", Faible:"#f0fdf4" }[n] || "#f8fafc";
}

function parseExcelRows(rows, processName) {
  const result = [];
  let prev = ["","",""];
  let idx = 1;
  rows.forEach(row => {
    if (!row[4] && !row[20]) return;
    const p = [row[0]||prev[0], row[1]||prev[1], row[2]||prev[2]];
    if(row[0]) prev[0]=row[0]; if(row[1]) prev[1]=row[1]; if(row[2]) prev[2]=row[2];
    const pB=Number(row[8])||0, iB=Number(row[9])||0;
    const pN=Number(row[16])||0, iN=Number(row[17])||0;
    const pd = v => { if(!v) return null; if(v instanceof Date) return v.toISOString().split("T")[0]; const d=new Date(v); return isNaN(d)?null:d.toISOString().split("T")[0]; };
    const cB = pB*iB;
    const cN = pN*iN;
    const lvl = c => c>=12?"Critique":c>=8?"Élevé":c>=4?"Modéré":"Faible";
    result.push({
      ref_id: `R-${String(idx++).padStart(3,"0")}`,
      processus: String(p[0]||processName||"").trim(),
      sous_processus: String(p[1]||"").trim(),
      activite: String(p[2]||"").trim(),
      risque: String(row[4]||"").replace(/\n/g," ").trim(),
      cause: String(row[5]||"").trim(),
      impact_type: String(row[6]||"").trim(),
      type_risque: String(row[7]||"").trim(),
      p_brut:pB, i_brut:iB, c_brut:cB, niveau_brut:lvl(cB),
      p_net:pN, i_net:iN, c_net:cN, niveau_net:lvl(cN),
      controle_existant: String(row[11]||"").replace(/\n/g," ").trim(),
      maturite: String(row[15]||"").trim(),
      option_traitement: String(row[19]||"").trim(),
      plan_action: String(row[20]||"").replace(/\n/g," ").trim(),
      categorie_pa: String(row[21]||"").trim(),
      responsable: String(row[22]||"").trim(),
      date_impl: pd(row[23]),
      date_revue: pd(row[24]),
      statut: String(row[25]||"Non débuté").trim()||"Non débuté",
      observations: String(row[26]||"").trim(),
      avancement: 0,
    });
  });
  return result;
}

// ─── Composants UI ────────────────────────────────────────────────────────────
const Pill = ({ n }) => (
  <span style={{ display:"inline-block", padding:"2px 10px", borderRadius:20, fontSize:11, fontWeight:600, background:niveauBg(n), color:niveauColor(n) }}>{n}</span>
);

const StatusBadge = ({ s }) => {
  const map = { "En cours":["#dbeafe","#1e40af"], "A initier":["#fef9c3","#854d0e"], "Terminé":["#dcfce7","#15803d"], "Non débuté":["#f1f5f9","#64748b"], "Annulé":["#fef2f2","#991b1b"] };
  const [bg,fg] = map[s]||["#f1f5f9","#64748b"];
  return <span style={{ display:"inline-block", padding:"2px 10px", borderRadius:20, fontSize:11, fontWeight:500, background:bg, color:fg }}>{s}</span>;
};

const DeadlineBadge = ({ days }) => {
  if (days===null) return null;
  if (days<0) return <span style={{color:"#dc2626",fontWeight:700,fontSize:11}}>En retard {Math.abs(days)}j</span>;
  if (days<=7) return <span style={{color:"#dc2626",fontWeight:600,fontSize:11}}>🔴 {days}j</span>;
  if (days<=30) return <span style={{color:"#d97706",fontWeight:600,fontSize:11}}>🟡 {days}j</span>;
  return <span style={{color:"#64748b",fontSize:11}}>{days}j</span>;
};

const KPI = ({ icon, label, value, sub, color, onClick }) => (
  <div onClick={onClick} style={{ background:"#fff", border:`0.5px solid #e2e8f0`, borderLeft:`4px solid ${color}`, borderRadius:12, padding:"16px 20px", cursor:onClick?"pointer":"default", transition:"box-shadow 0.15s" }}
    onMouseEnter={e => onClick && (e.currentTarget.style.boxShadow="0 4px 12px rgba(0,0,0,0.08)")}
    onMouseLeave={e => e.currentTarget.style.boxShadow=""}>
    <div style={{fontSize:11,color:"#94a3b8",textTransform:"uppercase",letterSpacing:"0.06em",marginBottom:6}}>{icon} {label}</div>
    <div style={{fontSize:30,fontWeight:700,color:"#0f172a",lineHeight:1}}>{value}</div>
    {sub && <div style={{fontSize:11,color:"#64748b",marginTop:6}}>{sub}</div>}
  </div>
);

function Modal({ title, onClose, children }) {
  return (
    <div style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.45)",zIndex:200,display:"flex",alignItems:"center",justifyContent:"center",padding:16}}>
      <div style={{background:"#fff",borderRadius:16,padding:"1.75rem",width:"100%",maxWidth:560,maxHeight:"90vh",overflowY:"auto",boxShadow:"0 20px 60px rgba(0,0,0,0.2)"}}>
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:"1.25rem"}}>
          <div style={{fontSize:16,fontWeight:700,color:"#0f172a"}}>{title}</div>
          <button onClick={onClose} style={{background:"none",border:"none",fontSize:22,cursor:"pointer",color:"#94a3b8",lineHeight:1}}>×</button>
        </div>
        {children}
      </div>
    </div>
  );
}

function Input({ label, ...props }) {
  return (
    <div style={{marginBottom:12}}>
      {label && <label style={{display:"block",fontSize:12,fontWeight:500,color:"#374151",marginBottom:4}}>{label}</label>}
      <input style={{width:"100%",padding:"8px 12px",border:"1px solid #e2e8f0",borderRadius:8,fontSize:13,boxSizing:"border-box",outline:"none"}} {...props} />
    </div>
  );
}

// ─── APP PRINCIPALE ───────────────────────────────────────────────────────────
export default function App() {
  const [page, setPage] = useState("dashboard");
  const [risks, setRisks] = useState([]);
  const [team, setTeam] = useState([]);
  const [loading, setLoading] = useState(false);
  const [toast, setToast] = useState(null);
  const [selected, setSelected] = useState(null);
  const [filterLevel, setFilterLevel] = useState("all");
  const [filterProc, setFilterProc] = useState("all");
  const [filterStatut, setFilterStatut] = useState("all");
  const [search, setSearch] = useState("");
  const [comments, setComments] = useState([]);
  const [newComment, setNewComment] = useState("");
  const [commentAuthor, setCommentAuthor] = useState("Kevin N.");
  const [showAlertModal, setShowAlertModal] = useState(false);
  const [showTeamModal, setShowTeamModal] = useState(false);
  const [showImportModal, setShowImportModal] = useState(false);
  const [alertRisks, setAlertRisks] = useState([]);
  const [alertRecipients, setAlertRecipients] = useState("");
  const [alertMessage, setAlertMessage] = useState("");
  const [alertSending, setAlertSending] = useState(false);
  const [newMember, setNewMember] = useState({name:"",email:"",role:""});
  const [importProcessName, setImportProcessName] = useState("");
  const [importProcessCode, setImportProcessCode] = useState("");
  const fileRef = useRef();

  const notify = (msg, type="ok") => {
    setToast({ msg, type });
    setTimeout(()=>setToast(null), 4000);
  };

  // Load data
  const loadRisks = useCallback(async () => {
    setLoading(true);
    try {
      const data = await sb("risks?select=*&order=c_brut.desc");
      setRisks(data || []);
    } catch(e) { notify("Erreur chargement: "+e.message,"err"); }
    setLoading(false);
  }, []);

  const loadTeam = useCallback(async () => {
    try { const d = await sb("team_members?select=*&order=name"); setTeam(d||[]); } catch{}
  }, []);

  const loadComments = useCallback(async (riskId) => {
    try { const d = await sb(`comments?risk_id=eq.${riskId}&order=created_at.desc`); setComments(d||[]); } catch{}
  }, []);

  useEffect(() => { loadRisks(); loadTeam(); }, []);
  useEffect(() => { if(selected) loadComments(selected.id); }, [selected]);

  // Stats
  const critique = risks.filter(r=>r.niveau_brut==="Critique").length;
  const eleve = risks.filter(r=>r.niveau_brut==="Élevé").length;
  const modere = risks.filter(r=>r.niveau_brut==="Modéré").length;
  const withPlan = risks.filter(r=>r.plan_action&&r.plan_action!=="None"&&r.plan_action.trim()).length;
  const alertsCount = risks.filter(r=>{ const d=daysUntil(r.date_impl); return d!==null&&d<=14&&r.statut!=="Terminé"; }).length;

  // Processes list
  const processes = ["all",...new Set(risks.map(r=>r.processus).filter(Boolean))];

  // Filtered
  const filtered = risks.filter(r => {
    if (filterLevel!=="all" && r.niveau_brut!==filterLevel) return false;
    if (filterProc!=="all" && r.processus!==filterProc) return false;
    if (filterStatut!=="all" && r.statut!==filterStatut) return false;
    if (search && !r.risque?.toLowerCase().includes(search.toLowerCase()) &&
        !r.responsable?.toLowerCase().includes(search.toLowerCase())) return false;
    return true;
  });

  // Update risk
  const updateRisk = async (id, patch) => {
    try {
      await sb(`risks?id=eq.${id}`, { method:"PATCH", body:JSON.stringify(patch), headers:{"Prefer":"return=minimal"} });
      setRisks(prev => prev.map(r => r.id===id ? {...r,...patch} : r));
      if(selected?.id===id) setSelected(s=>({...s,...patch}));
    } catch(e) { notify("Erreur mise à jour: "+e.message,"err"); }
  };

  // Add comment
  const addComment = async () => {
    if (!newComment.trim() || !selected) return;
    try {
      await sb("comments", { method:"POST", body:JSON.stringify({ risk_id:selected.id, author_name:commentAuthor, content:newComment }) });
      setNewComment("");
      loadComments(selected.id);
    } catch(e) { notify("Erreur commentaire: "+e.message,"err"); }
  };

  // Import Excel
  const handleFileImport = async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = async (ev) => {
      try {
        const wb = XLSX.read(ev.target.result, { type:"array", cellDates:true });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(ws, { header:1, defval:null });
        const dataRows = rows.slice(5).filter(r=>r[4]||r[20]);
        const parsed = parseExcelRows(dataRows, importProcessName || wb.SheetNames[0]);

        // Insert process
        const [proc] = await sb("processes", { method:"POST", body:JSON.stringify({ name:importProcessName||wb.SheetNames[0], code:importProcessCode, filename:file.name }) });
        // Attach process_id
        const withProc = parsed.map(r=>({...r, process_id:proc.id}));
        // Insert by batches of 50
        for(let i=0; i<withProc.length; i+=50) {
          await sb("risks", { method:"POST", body:JSON.stringify(withProc.slice(i,i+50)) });
        }
        notify(`✅ ${parsed.length} risques importés depuis "${file.name}"`);
        setShowImportModal(false);
        loadRisks();
      } catch(e) { notify("Erreur import: "+e.message,"err"); }
    };
    reader.readAsArrayBuffer(file);
    e.target.value="";
  };

  // Send alert emails
  const sendAlerts = async () => {
    const recipients = alertRecipients.split(/[,;\n]/).map(e=>e.trim()).filter(Boolean);
    if (!recipients.length) { notify("Ajoutez au moins un destinataire","err"); return; }
    const toAlert = alertRisks.length ? alertRisks : risks.filter(r=>{ const d=daysUntil(r.date_impl); return d!==null&&d<=14&&r.statut!=="Terminé"; });
    if (!toAlert.length) { notify("Aucun risque à signaler","err"); return; }
    setAlertSending(true);
    try {
      const res = await fetch("/api/send-alert", {
        method:"POST",
        headers:{"Content-Type":"application/json"},
        body:JSON.stringify({ recipients, risks:toAlert, customMessage:alertMessage, senderName:"Kevin Nguessan — DRCC", apiKey: process.env.NEXT_PUBLIC_SUPABASE_ANON_KEY }),
      });
      const json = await res.json();
      if(!res.ok) throw new Error(json.error);
      // Log
      await sb("alert_logs", { method:"POST", body:JSON.stringify({ recipients, subject:`Alerte NSIA Risk 360 — ${toAlert.length} plan(s)`, sent_by:"kevin.nguessan@nsiaassurances.com" }) });
      notify(`📧 Alertes envoyées à ${recipients.length} destinataire(s)`);
      setShowAlertModal(false);
    } catch(e) { notify("Erreur envoi: "+e.message,"err"); }
    setAlertSending(false);
  };

  const addTeamMember = async () => {
    if(!newMember.name||!newMember.email) { notify("Nom et email requis","err"); return; }
    try {
      await sb("team_members",{method:"POST",body:JSON.stringify(newMember)});
      notify("✅ Membre ajouté");
      setNewMember({name:"",email:"",role:""});
      loadTeam();
    } catch(e) { notify("Erreur: "+e.message,"err"); }
  };

  const nav = (p) => { setPage(p); setSelected(null); setSearch(""); setFilterLevel("all"); setFilterProc("all"); setFilterStatut("all"); };

  const SIDEBAR = [
    {id:"dashboard",icon:"📊",label:"Tableau de bord"},
    {id:"risks",icon:"⚠️",label:"Registre des risques"},
    {id:"actions",icon:"✅",label:"Plans d'action"},
    {id:"alerts",icon:"🔔",label:`Alertes (${alertsCount})`},
    {id:"import",icon:"📂",label:"Import Excel"},
    {id:"team",icon:"👥",label:"Équipe"},
  ];

  return (
    <div style={{display:"flex",minHeight:"100vh",fontFamily:"'Segoe UI',system-ui,sans-serif",background:"#f1f5f9"}}>

      {/* ── SIDEBAR ── */}
      <div style={{width:220,background:"#0f172a",color:"#fff",padding:"1.5rem 0",flexShrink:0,position:"sticky",top:0,height:"100vh",overflowY:"auto"}}>
        <div style={{padding:"0 1.25rem 1.5rem",borderBottom:"1px solid rgba(255,255,255,0.08)",marginBottom:"0.75rem"}}>
          <div style={{width:42,height:42,background:"linear-gradient(135deg,#3b82f6,#1d4ed8)",borderRadius:12,display:"flex",alignItems:"center",justifyContent:"center",marginBottom:10,fontSize:22}}>🛡️</div>
          <div style={{fontSize:15,fontWeight:700,letterSpacing:"-0.3px"}}>NSIA Risk 360</div>
          <div style={{fontSize:11,color:"rgba(255,255,255,0.35)",marginTop:2}}>Gestion des risques · Temps réel</div>
        </div>
        {SIDEBAR.map(item=>(
          <div key={item.id} onClick={()=>nav(item.id)}
            style={{display:"flex",alignItems:"center",gap:10,padding:"10px 1.25rem",cursor:"pointer",fontSize:13,
              color:page===item.id?"#fff":"rgba(255,255,255,0.5)",
              background:page===item.id?"rgba(59,130,246,0.18)":"transparent",
              borderLeft:page===item.id?"3px solid #3b82f6":"3px solid transparent",transition:"all 0.15s"}}>
            <span style={{fontSize:16}}>{item.icon}</span>{item.label}
          </div>
        ))}
        <div style={{margin:"1.5rem 1rem 0",padding:"12px",background:"rgba(255,255,255,0.05)",borderRadius:10}}>
          <div style={{fontSize:10,color:"rgba(255,255,255,0.3)",marginBottom:3,textTransform:"uppercase",letterSpacing:"0.05em"}}>Admin</div>
          <div style={{fontSize:12,color:"#93c5fd",lineHeight:1.5}}>kevin.nguessan@<br/>nsiaassurances.com</div>
        </div>
      </div>

      {/* ── MAIN ── */}
      <div style={{flex:1,overflowY:"auto"}}>
        <div style={{padding:"1.75rem 2rem",maxWidth:1300,margin:"0 auto"}}>

          {/* Toast */}
          {toast && (
            <div style={{position:"fixed",top:20,right:20,zIndex:500,padding:"12px 20px",borderRadius:10,background:toast.type==="err"?"#dc2626":"#0f172a",color:"#fff",fontSize:13,boxShadow:"0 8px 24px rgba(0,0,0,0.3)",fontWeight:500}}>
              {toast.msg}
            </div>
          )}

          {/* ── DASHBOARD ── */}
          {page==="dashboard" && (
            <div>
              <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:"1.5rem"}}>
                <div>
                  <h1 style={{margin:0,fontSize:22,fontWeight:700,color:"#0f172a"}}>Tableau de bord · Vue 360°</h1>
                  <p style={{margin:"4px 0 0",fontSize:13,color:"#64748b"}}>{risks.length} risques · {processes.length-1} processus importés · Mis à jour en temps réel</p>
                </div>
                <div style={{display:"flex",gap:8}}>
                  <button onClick={()=>setShowAlertModal(true)} style={{padding:"8px 16px",background:"#dc2626",color:"#fff",border:"none",borderRadius:8,cursor:"pointer",fontSize:13,fontWeight:500}}>📧 Envoyer alertes</button>
                  <button onClick={()=>setShowImportModal(true)} style={{padding:"8px 16px",background:"#059669",color:"#fff",border:"none",borderRadius:8,cursor:"pointer",fontSize:13,fontWeight:500}}>📂 Importer Excel</button>
                </div>
              </div>

              <div style={{display:"grid",gridTemplateColumns:"repeat(4,1fr)",gap:14,marginBottom:20}}>
                <KPI icon="📋" label="Total risques" value={risks.length} sub={`${processes.length-1} processus`} color="#64748b" onClick={()=>nav("risks")} />
                <KPI icon="🔴" label="Critiques" value={critique} sub={`${risks.length?Math.round(critique/risks.length*100):0}% du total`} color="#dc2626" onClick={()=>{nav("risks");setFilterLevel("Critique");}} />
                <KPI icon="🟠" label="Élevés" value={eleve} sub={`${risks.length?Math.round(eleve/risks.length*100):0}% du total`} color="#d97706" onClick={()=>{nav("risks");setFilterLevel("Élevé");}} />
                <KPI icon="🔔" label="Alertes échéances" value={alertsCount} sub="Plans à ≤ 14 jours" color="#ef4444" onClick={()=>nav("alerts")} />
              </div>

              <div style={{display:"grid",gridTemplateColumns:"2fr 1fr",gap:16,marginBottom:16}}>
                <div style={{background:"#fff",border:"0.5px solid #e2e8f0",borderRadius:14,padding:"1.5rem"}}>
                  <div style={{fontWeight:700,fontSize:15,color:"#0f172a",marginBottom:14}}>⚠️ Top risques critiques (criticité brute ≥ 12)</div>
                  {loading ? <div style={{color:"#94a3b8",fontSize:13}}>Chargement…</div> : (
                    <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
                      <thead>
                        <tr style={{borderBottom:"1px solid #f1f5f9"}}>
                          {["#","Risque","Brut","Net","Responsable","Échéance"].map(h=>(
                            <th key={h} style={{textAlign:"left",padding:"4px 8px",color:"#94a3b8",fontWeight:500,fontSize:11}}>{h}</th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {risks.filter(r=>r.c_brut>=12).slice(0,6).map(r=>(
                          <tr key={r.id} onClick={()=>{setSelected(r);nav("risks");}} style={{cursor:"pointer",borderBottom:"1px solid #f8fafc"}}
                            onMouseEnter={e=>e.currentTarget.style.background="#f8fafc"} onMouseLeave={e=>e.currentTarget.style.background=""}>
                            <td style={{padding:"8px",color:"#94a3b8"}}>{r.ref_id}</td>
                            <td style={{padding:"8px",maxWidth:260,color:"#0f172a",lineHeight:1.4}}>{r.risque?.slice(0,80)}{r.risque?.length>80?"…":""}</td>
                            <td style={{padding:"8px"}}><Pill n={r.niveau_brut} /></td>
                            <td style={{padding:"8px"}}><Pill n={r.niveau_net} /></td>
                            <td style={{padding:"8px",color:"#374151"}}>{r.responsable?.slice(0,18)||"—"}</td>
                            <td style={{padding:"8px"}}><DeadlineBadge days={daysUntil(r.date_impl)} /></td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  )}
                </div>
                <div style={{display:"flex",flexDirection:"column",gap:12}}>
                  <div style={{background:"#fff",border:"0.5px solid #e2e8f0",borderRadius:14,padding:"1.25rem",flex:1}}>
                    <div style={{fontWeight:700,fontSize:14,color:"#0f172a",marginBottom:12}}>Répartition par niveau</div>
                    {[["Critique",critique,"#dc2626"],["Élevé",eleve,"#d97706"],["Modéré",modere,"#2563eb"],["Faible",risks.length-critique-eleve-modere,"#16a34a"]].map(([label,val,color])=>(
                      <div key={label} style={{marginBottom:10}}>
                        <div style={{display:"flex",justifyContent:"space-between",fontSize:12,marginBottom:3}}>
                          <span style={{color:"#374151"}}>{label}</span>
                          <span style={{fontWeight:600,color}}>{val}</span>
                        </div>
                        <div style={{height:6,background:"#f1f5f9",borderRadius:3}}>
                          <div style={{height:6,background:color,borderRadius:3,width:`${risks.length?Math.round(val/risks.length*100):0}%`,transition:"width 0.5s"}} />
                        </div>
                      </div>
                    ))}
                  </div>
                  <div style={{background:"#fff",border:"0.5px solid #e2e8f0",borderRadius:14,padding:"1.25rem"}}>
                    <div style={{fontWeight:700,fontSize:14,color:"#0f172a",marginBottom:10}}>Plans d'action</div>
                    {[["En cours",risks.filter(r=>r.statut==="En cours").length,"#2563eb"],["À initier",risks.filter(r=>r.statut==="A initier").length,"#d97706"],["Terminés",risks.filter(r=>r.statut==="Terminé").length,"#16a34a"]].map(([l,v,c])=>(
                      <div key={l} style={{display:"flex",justifyContent:"space-between",alignItems:"center",padding:"6px 0",borderBottom:"1px solid #f8fafc"}}>
                        <span style={{fontSize:12,color:"#374151"}}>{l}</span>
                        <span style={{fontSize:16,fontWeight:700,color:c}}>{v}</span>
                      </div>
                    ))}
                  </div>
                </div>
              </div>

              {/* Maturité */}
              <div style={{background:"#fff",border:"0.5px solid #e2e8f0",borderRadius:14,padding:"1.25rem"}}>
                <div style={{fontWeight:700,fontSize:14,color:"#0f172a",marginBottom:12}}>Maturité des contrôles internes</div>
                <div style={{display:"grid",gridTemplateColumns:"repeat(4,1fr)",gap:10}}>
                  {[["Fort","#16a34a"],["Adéquat","#2563eb"],["Partiel","#d97706"],["Inexistant","#dc2626"]].map(([m,c])=>(
                    <div key={m} style={{padding:"14px",borderRadius:10,border:`1.5px solid ${c}25`,background:`${c}08`,textAlign:"center"}}>
                      <div style={{fontSize:24,fontWeight:700,color:c}}>{risks.filter(r=>r.maturite===m).length}</div>
                      <div style={{fontSize:12,color:c,marginTop:2}}>{m}</div>
                    </div>
                  ))}
                </div>
              </div>
            </div>
          )}

          {/* ── RISQUES ── */}
          {page==="risks" && !selected && (
            <div>
              <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:"1.25rem"}}>
                <h2 style={{margin:0,fontSize:20,fontWeight:700,color:"#0f172a"}}>Registre des risques ({filtered.length}/{risks.length})</h2>
                <button onClick={()=>setShowImportModal(true)} style={{padding:"7px 16px",background:"#059669",color:"#fff",border:"none",borderRadius:8,cursor:"pointer",fontSize:13}}>📂 Importer</button>
              </div>
              <div style={{display:"flex",gap:8,marginBottom:12,flexWrap:"wrap"}}>
                <input value={search} onChange={e=>setSearch(e.target.value)} placeholder="Rechercher risque, responsable…"
                  style={{padding:"7px 12px",border:"1px solid #e2e8f0",borderRadius:8,fontSize:13,width:260,outline:"none"}} />
                <select value={filterLevel} onChange={e=>setFilterLevel(e.target.value)}
                  style={{padding:"7px 12px",border:"1px solid #e2e8f0",borderRadius:8,fontSize:13,outline:"none"}}>
                  <option value="all">Tous niveaux</option>
                  {["Critique","Élevé","Modéré","Faible"].map(l=><option key={l}>{l}</option>)}
                </select>
                <select value={filterProc} onChange={e=>setFilterProc(e.target.value)}
                  style={{padding:"7px 12px",border:"1px solid #e2e8f0",borderRadius:8,fontSize:13,outline:"none",maxWidth:220}}>
                  {processes.map(p=><option key={p} value={p}>{p==="all"?"Tous processus":p.slice(0,35)}</option>)}
                </select>
                <select value={filterStatut} onChange={e=>setFilterStatut(e.target.value)}
                  style={{padding:"7px 12px",border:"1px solid #e2e8f0",borderRadius:8,fontSize:13,outline:"none"}}>
                  <option value="all">Tous statuts</option>
                  {["Non débuté","A initier","En cours","Terminé","Annulé"].map(s=><option key={s}>{s}</option>)}
                </select>
              </div>
              <div style={{background:"#fff",border:"0.5px solid #e2e8f0",borderRadius:14,overflow:"auto"}}>
                {loading ? <div style={{padding:"2rem",textAlign:"center",color:"#94a3b8"}}>Chargement…</div> : (
                  <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
                    <thead>
                      <tr style={{background:"#f8fafc",borderBottom:"1px solid #e2e8f0"}}>
                        {["#","Risque","Processus","Niveau brut","Niveau net","Maturité","Responsable","Échéance","Statut"].map(h=>(
                          <th key={h} style={{textAlign:"left",padding:"10px 10px",color:"#64748b",fontWeight:500,fontSize:11,whiteSpace:"nowrap"}}>{h}</th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {filtered.map(r=>(
                        <tr key={r.id} onClick={()=>setSelected(r)} style={{cursor:"pointer",borderBottom:"1px solid #f1f5f9"}}
                          onMouseEnter={e=>e.currentTarget.style.background="#f8fafc"} onMouseLeave={e=>e.currentTarget.style.background=""}>
                          <td style={{padding:"9px 10px",color:"#94a3b8"}}>{r.ref_id}</td>
                          <td style={{padding:"9px 10px",maxWidth:280,color:"#0f172a",lineHeight:1.4}}>{r.risque?.slice(0,90)}{r.risque?.length>90?"…":""}</td>
                          <td style={{padding:"9px 10px",color:"#64748b",fontSize:11}}>{r.processus?.slice(0,30)}</td>
                          <td style={{padding:"9px 10px"}}><Pill n={r.niveau_brut} /></td>
                          <td style={{padding:"9px 10px"}}><Pill n={r.niveau_net} /></td>
                          <td style={{padding:"9px 10px",fontSize:11,color:r.maturite==="Inexistant"?"#dc2626":r.maturite==="Partiel"?"#d97706":r.maturite==="Fort"?"#16a34a":"#2563eb"}}>{r.maturite||"—"}</td>
                          <td style={{padding:"9px 10px",fontSize:11}}>{r.responsable?.slice(0,18)||"—"}</td>
                          <td style={{padding:"9px 10px"}}><DeadlineBadge days={daysUntil(r.date_impl)} /></td>
                          <td style={{padding:"9px 10px"}}><StatusBadge s={r.statut} /></td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </div>
            </div>
          )}

          {/* ── DETAIL RISQUE ── */}
          {page==="risks" && selected && (
            <div>
              <button onClick={()=>setSelected(null)} style={{padding:"6px 14px",background:"transparent",border:"1px solid #e2e8f0",borderRadius:8,cursor:"pointer",fontSize:13,color:"#64748b",marginBottom:16}}>← Retour</button>
              <div style={{background:"#fff",border:"0.5px solid #e2e8f0",borderRadius:14,padding:"1.5rem",marginBottom:14}}>
                <div style={{display:"flex",justifyContent:"space-between",flexWrap:"wrap",gap:10}}>
                  <div style={{flex:1}}>
                    <div style={{fontSize:11,color:"#94a3b8",marginBottom:4}}>{selected.ref_id} · {selected.processus}</div>
                    <h2 style={{margin:0,fontSize:16,fontWeight:700,color:"#0f172a",lineHeight:1.4}}>{selected.risque}</h2>
                  </div>
                  <div style={{display:"flex",gap:8,alignItems:"flex-start",flexWrap:"wrap"}}>
                    <Pill n={selected.niveau_brut} />
                    <button onClick={()=>{setAlertRisks([selected]);setAlertRecipients(team.map(t=>t.email).join(", "));setShowAlertModal(true);}}
                      style={{padding:"6px 14px",background:"#dc2626",color:"#fff",border:"none",borderRadius:8,cursor:"pointer",fontSize:12,fontWeight:500}}>
                      📧 Alerter équipe
                    </button>
                  </div>
                </div>
                <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:10,marginTop:16}}>
                  {[["Criticité brute",`${selected.c_brut}/16 (${selected.niveau_brut})`],["Criticité nette",`${selected.c_net}/16 (${selected.niveau_net})`],["Maturité",selected.maturite||"—"],["Type de risque",selected.type_risque||"—"],["Impact",selected.impact_type||"—"],["Option",selected.option_traitement||"—"]].map(([k,v])=>(
                    <div key={k} style={{background:"#f8fafc",borderRadius:8,padding:"10px 14px"}}>
                      <div style={{fontSize:10,color:"#94a3b8",marginBottom:3}}>{k}</div>
                      <div style={{fontSize:13,fontWeight:500,color:"#0f172a"}}>{v}</div>
                    </div>
                  ))}
                </div>
              </div>

              <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:14}}>
                {selected.plan_action && (
                  <div style={{background:"#fff",border:"0.5px solid #e2e8f0",borderRadius:14,padding:"1.25rem"}}>
                    <div style={{fontWeight:700,fontSize:14,marginBottom:10}}>📋 Plan d'action</div>
                    <p style={{fontSize:13,color:"#374151",lineHeight:1.6,margin:"0 0 14px"}}>{selected.plan_action}</p>
                    <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8,fontSize:12,marginBottom:14}}>
                      <div><span style={{color:"#94a3b8"}}>Responsable:</span> <strong>{selected.responsable||"—"}</strong></div>
                      <div><span style={{color:"#94a3b8"}}>Catégorie:</span> {selected.categorie_pa||"—"}</div>
                      <div><span style={{color:"#94a3b8"}}>Échéance:</span> {selected.date_impl||"—"} <DeadlineBadge days={daysUntil(selected.date_impl)} /></div>
                      <div><span style={{color:"#94a3b8"}}>Revue:</span> {selected.date_revue||"—"}</div>
                    </div>
                    <div style={{marginBottom:12}}>
                      <label style={{fontSize:12,fontWeight:500,color:"#374151"}}>Statut</label>
                      <select value={selected.statut} onChange={e=>updateRisk(selected.id,{statut:e.target.value})}
                        style={{display:"block",marginTop:4,width:"100%",padding:"7px 10px",border:"1px solid #e2e8f0",borderRadius:8,fontSize:13,outline:"none"}}>
                        {["Non débuté","A initier","En cours","Terminé","Annulé"].map(s=><option key={s}>{s}</option>)}
                      </select>
                    </div>
                    <div>
                      <div style={{display:"flex",justifyContent:"space-between",fontSize:12,color:"#64748b",marginBottom:4}}>
                        <span>Avancement</span><span style={{fontWeight:600}}>{selected.avancement||0}%</span>
                      </div>
                      <input type="range" min={0} max={100} step={5} value={selected.avancement||0}
                        onChange={e=>updateRisk(selected.id,{avancement:Number(e.target.value)})}
                        style={{width:"100%",marginBottom:4}} />
                      <div style={{height:6,background:"#f1f5f9",borderRadius:3}}>
                        <div style={{height:6,borderRadius:3,transition:"width 0.3s",
                          background:(selected.avancement||0)>=100?"#16a34a":(selected.avancement||0)>=50?"#2563eb":"#d97706",
                          width:`${selected.avancement||0}%`}} />
                      </div>
                    </div>
                  </div>
                )}

                <div style={{background:"#fff",border:"0.5px solid #e2e8f0",borderRadius:14,padding:"1.25rem"}}>
                  <div style={{fontWeight:700,fontSize:14,marginBottom:10}}>💬 Commentaires ({comments.length})</div>
                  <div style={{maxHeight:200,overflowY:"auto",marginBottom:12}}>
                    {comments.map(c=>(
                      <div key={c.id} style={{background:"#f8fafc",borderRadius:8,padding:"10px 12px",marginBottom:8}}>
                        <div style={{fontSize:11,color:"#94a3b8",marginBottom:3}}>{c.author_name} · {new Date(c.created_at).toLocaleDateString("fr-FR")}</div>
                        <div style={{fontSize:13,color:"#374151"}}>{c.content}</div>
                      </div>
                    ))}
                    {!comments.length && <div style={{fontSize:12,color:"#94a3b8"}}>Aucun commentaire.</div>}
                  </div>
                  <input value={commentAuthor} onChange={e=>setCommentAuthor(e.target.value)} placeholder="Votre nom"
                    style={{width:"100%",padding:"7px 10px",border:"1px solid #e2e8f0",borderRadius:8,fontSize:12,marginBottom:6,boxSizing:"border-box",outline:"none"}} />
                  <div style={{display:"flex",gap:6}}>
                    <input value={newComment} onChange={e=>setNewComment(e.target.value)} placeholder="Ajouter un commentaire…"
                      onKeyDown={e=>e.key==="Enter"&&addComment()}
                      style={{flex:1,padding:"7px 10px",border:"1px solid #e2e8f0",borderRadius:8,fontSize:12,outline:"none"}} />
                    <button onClick={addComment} style={{padding:"7px 14px",background:"#0f172a",color:"#fff",border:"none",borderRadius:8,cursor:"pointer",fontSize:12}}>Ajouter</button>
                  </div>
                </div>

                {selected.controle_existant && (
                  <div style={{background:"#fff",border:"0.5px solid #e2e8f0",borderRadius:14,padding:"1.25rem"}}>
                    <div style={{fontWeight:700,fontSize:14,marginBottom:8}}>🛡️ Contrôle existant</div>
                    <p style={{fontSize:13,color:"#374151",lineHeight:1.6,margin:0}}>{selected.controle_existant}</p>
                  </div>
                )}
              </div>
            </div>
          )}

          {/* ── PLANS D'ACTION ── */}
          {page==="actions" && (
            <div>
              <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:"1.25rem"}}>
                <h2 style={{margin:0,fontSize:20,fontWeight:700,color:"#0f172a"}}>Plans d'action</h2>
                <button onClick={()=>{setAlertRisks([]);setAlertRecipients(team.map(t=>t.email).join(", "));setShowAlertModal(true);}}
                  style={{padding:"8px 16px",background:"#dc2626",color:"#fff",border:"none",borderRadius:8,cursor:"pointer",fontSize:13,fontWeight:500}}>
                  📧 Alerter tous les responsables
                </button>
              </div>
              <div style={{display:"flex",gap:6,marginBottom:12}}>
                {[["all","Tous",withPlan],["En cours","En cours",risks.filter(r=>r.statut==="En cours").length],["A initier","À initier",risks.filter(r=>r.statut==="A initier").length],["Non débuté","Non débuté",risks.filter(r=>r.statut==="Non débuté").length]].map(([v,l,c])=>(
                  <button key={v} onClick={()=>setFilterStatut(v)}
                    style={{padding:"5px 14px",borderRadius:20,border:"1px solid "+(filterStatut===v?"#3b82f6":"#e2e8f0"),background:filterStatut===v?"#3b82f6":"transparent",color:filterStatut===v?"#fff":"#64748b",fontSize:12,cursor:"pointer"}}>
                    {l} ({c})
                  </button>
                ))}
              </div>
              <div style={{background:"#fff",border:"0.5px solid #e2e8f0",borderRadius:14,overflow:"auto"}}>
                <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
                  <thead>
                    <tr style={{background:"#f8fafc",borderBottom:"1px solid #e2e8f0"}}>
                      {["#","Plan d'action","Processus","Responsable","Avancement","Échéance","Statut",""].map(h=>(
                        <th key={h} style={{textAlign:"left",padding:"10px",color:"#64748b",fontWeight:500,fontSize:11}}>{h}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {risks.filter(r=>r.plan_action&&r.plan_action!=="None"&&r.plan_action.trim()&&(filterStatut==="all"||r.statut===filterStatut)).map(r=>(
                      <tr key={r.id} style={{borderBottom:"1px solid #f1f5f9"}}
                        onMouseEnter={e=>e.currentTarget.style.background="#f8fafc"} onMouseLeave={e=>e.currentTarget.style.background=""}>
                        <td style={{padding:"9px 10px",color:"#94a3b8"}}>{r.ref_id}</td>
                        <td style={{padding:"9px 10px",maxWidth:260,color:"#0f172a",cursor:"pointer"}} onClick={()=>{setSelected(r);nav("risks");}}>{r.plan_action?.slice(0,80)}{r.plan_action?.length>80?"…":""}</td>
                        <td style={{padding:"9px 10px",color:"#64748b",fontSize:11}}>{r.processus?.slice(0,25)}</td>
                        <td style={{padding:"9px 10px",fontSize:11}}>{r.responsable||"—"}</td>
                        <td style={{padding:"9px 10px",minWidth:120}}>
                          <div style={{display:"flex",alignItems:"center",gap:6}}>
                            <div style={{flex:1,height:5,background:"#f1f5f9",borderRadius:3}}>
                              <div style={{height:5,borderRadius:3,background:(r.avancement||0)>=100?"#16a34a":(r.avancement||0)>=50?"#2563eb":"#d97706",width:`${r.avancement||0}%`}} />
                            </div>
                            <span style={{fontSize:11,minWidth:26}}>{r.avancement||0}%</span>
                          </div>
                        </td>
                        <td style={{padding:"9px 10px"}}><DeadlineBadge days={daysUntil(r.date_impl)} /></td>
                        <td style={{padding:"9px 10px"}}><StatusBadge s={r.statut} /></td>
                        <td style={{padding:"9px 10px"}}>
                          <button onClick={()=>{setAlertRisks([r]);setAlertRecipients(r.responsable||"");setShowAlertModal(true);}}
                            style={{padding:"4px 10px",background:"transparent",border:"1px solid #e2e8f0",borderRadius:6,cursor:"pointer",fontSize:11,color:"#dc2626"}}>
                            📧 Alerter
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* ── ALERTES ── */}
          {page==="alerts" && (
            <div>
              <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:"1.25rem"}}>
                <h2 style={{margin:0,fontSize:20,fontWeight:700,color:"#0f172a"}}>🔔 Alertes & Échéances</h2>
                <button onClick={()=>{setAlertRisks([]);setAlertRecipients(team.map(t=>t.email).join(", "));setShowAlertModal(true);}}
                  style={{padding:"8px 18px",background:"#dc2626",color:"#fff",border:"none",borderRadius:8,cursor:"pointer",fontSize:13,fontWeight:600}}>
                  📧 Envoyer toutes les alertes
                </button>
              </div>
              {["🔴 En retard","🟡 Urgents (≤ 7 jours)","🟠 Proches (8–30 jours)"].map((title,si)=>{
                const ranges = [[-Infinity,0],[0,7],[7,30]];
                const [mn,mx] = ranges[si];
                const items = risks.filter(r=>{ const d=daysUntil(r.date_impl); return d!==null&&r.statut!=="Terminé"&&r.plan_action&&d>=mn&&d<mx; }).sort((a,b)=>(daysUntil(a.date_impl)||0)-(daysUntil(b.date_impl)||0));
                if(!items.length) return null;
                return (
                  <div key={title} style={{background:"#fff",border:"0.5px solid #e2e8f0",borderRadius:14,padding:"1.25rem",marginBottom:14}}>
                    <div style={{fontWeight:700,fontSize:14,marginBottom:12}}>{title} ({items.length})</div>
                    {items.map(r=>(
                      <div key={r.id} style={{display:"flex",justifyContent:"space-between",alignItems:"center",padding:"10px 12px",borderRadius:8,border:"1px solid #f1f5f9",marginBottom:8,cursor:"pointer"}}
                        onClick={()=>{setSelected(r);nav("risks");}}
                        onMouseEnter={e=>e.currentTarget.style.background="#f8fafc"} onMouseLeave={e=>e.currentTarget.style.background=""}>
                        <div>
                          <div style={{fontSize:12,fontWeight:500,color:"#0f172a"}}>{r.risque?.slice(0,90)}…</div>
                          <div style={{fontSize:11,color:"#64748b",marginTop:2}}>{r.ref_id} · Responsable: <strong>{r.responsable||"Non défini"}</strong></div>
                          {r.plan_action&&<div style={{fontSize:11,color:"#64748b",marginTop:1}}>Plan: {r.plan_action.slice(0,60)}…</div>}
                        </div>
                        <div style={{textAlign:"right",marginLeft:16,flexShrink:0,display:"flex",flexDirection:"column",gap:4,alignItems:"flex-end"}}>
                          <DeadlineBadge days={daysUntil(r.date_impl)} />
                          <StatusBadge s={r.statut} />
                          <button onClick={e=>{e.stopPropagation();setAlertRisks([r]);setAlertRecipients(r.responsable||"");setShowAlertModal(true);}}
                            style={{padding:"3px 10px",background:"transparent",border:"1px solid #fecaca",borderRadius:6,cursor:"pointer",fontSize:11,color:"#dc2626"}}>
                            📧 Alerter
                          </button>
                        </div>
                      </div>
                    ))}
                  </div>
                );
              })}
              {alertsCount===0&&<div style={{textAlign:"center",padding:"3rem",color:"#94a3b8"}}>✅ Aucune alerte urgente en ce moment.</div>}
            </div>
          )}

          {/* ── IMPORT ── */}
          {page==="import" && (
            <div>
              <h2 style={{margin:"0 0 1.25rem",fontSize:20,fontWeight:700,color:"#0f172a"}}>📂 Import de cartographies Excel</h2>
              <div style={{background:"#fff",border:"2px dashed #cbd5e1",borderRadius:14,padding:"3rem",textAlign:"center",marginBottom:16}}>
                <div style={{fontSize:44,marginBottom:14}}>📊</div>
                <div style={{fontSize:15,fontWeight:600,color:"#0f172a",marginBottom:6}}>Sélectionner une fiche de cartographie des risques</div>
                <div style={{fontSize:12,color:"#64748b",marginBottom:20,lineHeight:1.6}}>
                  Format NSIA : colonnes Processus, Risque, P, I, Plan d'action, Responsable, Date d'implémentation, Statut…<br/>
                  La plateforme s'actualise automatiquement après chaque import.
                </div>
                <div style={{display:"flex",gap:12,justifyContent:"center",marginBottom:20,flexWrap:"wrap"}}>
                  <div>
                    <label style={{fontSize:12,fontWeight:500,color:"#374151",display:"block",marginBottom:4}}>Nom du processus</label>
                    <input value={importProcessName} onChange={e=>setImportProcessName(e.target.value)} placeholder="ex: PM4 – Gérer le risque"
                      style={{padding:"8px 12px",border:"1px solid #e2e8f0",borderRadius:8,fontSize:13,width:240,outline:"none"}} />
                  </div>
                  <div>
                    <label style={{fontSize:12,fontWeight:500,color:"#374151",display:"block",marginBottom:4}}>Code processus</label>
                    <input value={importProcessCode} onChange={e=>setImportProcessCode(e.target.value)} placeholder="ex: PM4"
                      style={{padding:"8px 12px",border:"1px solid #e2e8f0",borderRadius:8,fontSize:13,width:120,outline:"none"}} />
                  </div>
                </div>
                <input ref={fileRef} type="file" accept=".xlsx,.xls" onChange={handleFileImport} style={{display:"none"}} />
                <button onClick={()=>fileRef.current.click()}
                  style={{padding:"12px 28px",background:"#3b82f6",color:"#fff",border:"none",borderRadius:10,cursor:"pointer",fontSize:14,fontWeight:600}}>
                  Choisir un fichier Excel
                </button>
              </div>
              <div style={{background:"#fff",border:"0.5px solid #e2e8f0",borderRadius:14,padding:"1.25rem"}}>
                <div style={{fontWeight:700,fontSize:14,marginBottom:10}}>📁 Processus importés</div>
                {processes.filter(p=>p!=="all").length===0
                  ? <div style={{fontSize:13,color:"#94a3b8"}}>Aucun processus importé.</div>
                  : processes.filter(p=>p!=="all").map(p=>(
                    <div key={p} style={{padding:"8px 12px",borderRadius:8,background:"#f8fafc",marginBottom:6,display:"flex",justifyContent:"space-between",alignItems:"center"}}>
                      <span style={{fontSize:13,color:"#0f172a"}}>{p}</span>
                      <span style={{fontSize:11,color:"#64748b"}}>{risks.filter(r=>r.processus===p).length} risques</span>
                    </div>
                  ))}
              </div>
            </div>
          )}

          {/* ── ÉQUIPE ── */}
          {page==="team" && (
            <div>
              <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:"1.25rem"}}>
                <h2 style={{margin:0,fontSize:20,fontWeight:700,color:"#0f172a"}}>👥 Équipe & Accès</h2>
                <button onClick={()=>setShowTeamModal(true)}
                  style={{padding:"8px 16px",background:"#3b82f6",color:"#fff",border:"none",borderRadius:8,cursor:"pointer",fontSize:13,fontWeight:500}}>
                  + Ajouter un membre
                </button>
              </div>
              <div style={{background:"#eff6ff",border:"1px solid #bfdbfe",borderRadius:10,padding:"12px 16px",marginBottom:16,fontSize:13,color:"#1e40af"}}>
                💡 Partagez le lien de la plateforme avec votre équipe. Tous les membres ayant le lien peuvent accéder en lecture. Les admins peuvent modifier.
              </div>
              <div style={{background:"#fff",border:"0.5px solid #e2e8f0",borderRadius:14,overflow:"auto"}}>
                <table style={{width:"100%",borderCollapse:"collapse",fontSize:13}}>
                  <thead>
                    <tr style={{background:"#f8fafc",borderBottom:"1px solid #e2e8f0"}}>
                      {["Nom","Email","Rôle","Risques assignés","Plans en retard","Action"].map(h=>(
                        <th key={h} style={{textAlign:"left",padding:"10px 14px",color:"#64748b",fontWeight:500,fontSize:11}}>{h}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {team.map(m=>(
                      <tr key={m.id} style={{borderBottom:"1px solid #f1f5f9"}}>
                        <td style={{padding:"12px 14px",fontWeight:500,color:"#0f172a"}}>{m.name}</td>
                        <td style={{padding:"12px 14px",color:"#2563eb"}}>{m.email}</td>
                        <td style={{padding:"12px 14px",color:"#64748b"}}>{m.role||"—"}</td>
                        <td style={{padding:"12px 14px"}}>{risks.filter(r=>r.responsable?.includes(m.name)||r.responsable?.includes(m.email)).length}</td>
                        <td style={{padding:"12px 14px",color:"#dc2626",fontWeight:500}}>{risks.filter(r=>{ const d=daysUntil(r.date_impl); return (r.responsable?.includes(m.name)||r.responsable?.includes(m.email))&&d!==null&&d<0&&r.statut!=="Terminé"; }).length}</td>
                        <td style={{padding:"12px 14px"}}>
                          <button onClick={()=>{setAlertRisks([]);setAlertRecipients(m.email);setShowAlertModal(true);}}
                            style={{padding:"4px 10px",background:"transparent",border:"1px solid #e2e8f0",borderRadius:6,cursor:"pointer",fontSize:11,color:"#dc2626"}}>
                            📧 Alerter
                          </button>
                        </td>
                      </tr>
                    ))}
                    {!team.length && <tr><td colSpan={6} style={{padding:"2rem",textAlign:"center",color:"#94a3b8"}}>Aucun membre. Ajoutez votre équipe.</td></tr>}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </div>
      </div>

      {/* ── MODAL: ALERTE EMAIL ── */}
      {showAlertModal && (
        <Modal title="📧 Envoyer une alerte email" onClose={()=>setShowAlertModal(false)}>
          <div style={{background:"#fef2f2",border:"1px solid #fecaca",borderRadius:8,padding:"10px 14px",marginBottom:14,fontSize:12,color:"#991b1b"}}>
            {(alertRisks.length||risks.filter(r=>{const d=daysUntil(r.date_impl);return d!==null&&d<=14&&r.statut!=="Terminé";}).length)} plan(s) d'action seront inclus dans l'email
          </div>
          <div style={{marginBottom:12}}>
            <label style={{fontSize:12,fontWeight:500,color:"#374151",display:"block",marginBottom:4}}>Destinataires (séparés par virgule ou retour ligne)</label>
            <textarea value={alertRecipients} onChange={e=>setAlertRecipients(e.target.value)} rows={3}
              placeholder="kevin.nguessan@nsiaassurances.com&#10;collaborateur@nsiaassurances.com"
              style={{width:"100%",padding:"8px 12px",border:"1px solid #e2e8f0",borderRadius:8,fontSize:12,boxSizing:"border-box",outline:"none",resize:"vertical"}} />
            {team.length>0 && (
              <div style={{marginTop:6,display:"flex",gap:6,flexWrap:"wrap"}}>
                <span style={{fontSize:11,color:"#94a3b8"}}>Raccourcis équipe:</span>
                {team.map(m=>(
                  <button key={m.id} onClick={()=>setAlertRecipients(prev=>prev?prev+", "+m.email:m.email)}
                    style={{fontSize:11,padding:"2px 8px",borderRadius:20,border:"1px solid #bfdbfe",background:"#eff6ff",cursor:"pointer",color:"#1e40af"}}>
                    +{m.name}
                  </button>
                ))}
              </div>
            )}
          </div>
          <div style={{marginBottom:16}}>
            <label style={{fontSize:12,fontWeight:500,color:"#374151",display:"block",marginBottom:4}}>Message personnalisé (optionnel)</label>
            <textarea value={alertMessage} onChange={e=>setAlertMessage(e.target.value)} rows={3}
              placeholder="Bonjour, veuillez prendre connaissance des plans d'action arrivant à échéance et mettre à jour leur statut sur la plateforme…"
              style={{width:"100%",padding:"8px 12px",border:"1px solid #e2e8f0",borderRadius:8,fontSize:12,boxSizing:"border-box",outline:"none",resize:"vertical"}} />
          </div>
          <div style={{background:"#f8fafc",borderRadius:8,padding:"12px",marginBottom:16,fontSize:12,color:"#374151"}}>
            <strong>Aperçu de l'objet:</strong><br/>
            <span style={{color:"#64748b"}}>⚠️ NSIA Risk 360 — {alertRisks.length||alertsCount} plan(s) d'action à échéance · Action requise</span>
          </div>
          <div style={{display:"flex",gap:8,justifyContent:"flex-end"}}>
            <button onClick={()=>setShowAlertModal(false)} style={{padding:"8px 18px",border:"1px solid #e2e8f0",borderRadius:8,cursor:"pointer",background:"transparent",fontSize:13,color:"#64748b"}}>Annuler</button>
            <button onClick={sendAlerts} disabled={alertSending}
              style={{padding:"8px 20px",background:alertSending?"#94a3b8":"#dc2626",color:"#fff",border:"none",borderRadius:8,cursor:"pointer",fontSize:13,fontWeight:600}}>
              {alertSending?"📤 Envoi…":"📧 Envoyer l'alerte"}
            </button>
          </div>
        </Modal>
      )}

      {/* ── MODAL: MEMBRE ── */}
      {showTeamModal && (
        <Modal title="+ Ajouter un membre" onClose={()=>setShowTeamModal(false)}>
          <Input label="Nom complet" value={newMember.name} onChange={e=>setNewMember(p=>({...p,name:e.target.value}))} placeholder="Prénom Nom" />
          <Input label="Email professionnel" value={newMember.email} onChange={e=>setNewMember(p=>({...p,email:e.target.value}))} placeholder="prenom.nom@nsiaassurances.com" type="email" />
          <Input label="Rôle / Fonction" value={newMember.role} onChange={e=>setNewMember(p=>({...p,role:e.target.value}))} placeholder="Responsable risques, Auditeur interne…" />
          <div style={{display:"flex",gap:8,justifyContent:"flex-end",marginTop:16}}>
            <button onClick={()=>setShowTeamModal(false)} style={{padding:"8px 18px",border:"1px solid #e2e8f0",borderRadius:8,cursor:"pointer",background:"transparent",fontSize:13,color:"#64748b"}}>Annuler</button>
            <button onClick={addTeamMember} style={{padding:"8px 20px",background:"#3b82f6",color:"#fff",border:"none",borderRadius:8,cursor:"pointer",fontSize:13,fontWeight:600}}>Ajouter</button>
          </div>
        </Modal>
      )}

      {/* ── MODAL: IMPORT ── */}
      {showImportModal && (
        <Modal title="📂 Importer une fiche Excel" onClose={()=>setShowImportModal(false)}>
          <Input label="Nom du processus" value={importProcessName} onChange={e=>setImportProcessName(e.target.value)} placeholder="ex: PM4 – Gérer le risque et le contrôle" />
          <Input label="Code processus" value={importProcessCode} onChange={e=>setImportProcessCode(e.target.value)} placeholder="ex: PM4" />
          <div style={{background:"#eff6ff",borderRadius:8,padding:"10px 14px",marginBottom:14,fontSize:12,color:"#1e40af"}}>
            📋 Même canevas que votre fiche NSIA — la plateforme s'actualise automatiquement après import.
          </div>
          <input ref={fileRef} type="file" accept=".xlsx,.xls" onChange={e=>{handleFileImport(e);setShowImportModal(false);}} style={{display:"none"}} />
          <div style={{display:"flex",gap:8,justifyContent:"flex-end"}}>
            <button onClick={()=>setShowImportModal(false)} style={{padding:"8px 18px",border:"1px solid #e2e8f0",borderRadius:8,cursor:"pointer",background:"transparent",fontSize:13,color:"#64748b"}}>Annuler</button>
            <button onClick={()=>fileRef.current.click()} style={{padding:"8px 20px",background:"#059669",color:"#fff",border:"none",borderRadius:8,cursor:"pointer",fontSize:13,fontWeight:600}}>📂 Choisir le fichier</button>
          </div>
        </Modal>
      )}
    </div>
  );
}
