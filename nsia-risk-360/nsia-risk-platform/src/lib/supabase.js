// src/lib/supabase.js
import { createClient } from "@supabase/supabase-js";

const supabaseUrl = process.env.NEXT_PUBLIC_SUPABASE_URL;
const supabaseAnonKey = process.env.NEXT_PUBLIC_SUPABASE_ANON_KEY;

if (!supabaseUrl || !supabaseAnonKey) {
  throw new Error("Variables Supabase manquantes dans .env.local");
}

export const supabase = createClient(supabaseUrl, supabaseAnonKey);

// Helpers risques
export async function fetchRisks(filters = {}) {
  let query = supabase
    .from("risks")
    .select("*, processes(name, code, filename)")
    .order("c_brut", { ascending: false });

  if (filters.niveau) query = query.eq("niveau_brut", filters.niveau);
  if (filters.processus) query = query.eq("processus", filters.processus);
  if (filters.statut) query = query.eq("statut", filters.statut);
  if (filters.search) query = query.ilike("risque", `%${filters.search}%`);

  const { data, error } = await query;
  if (error) throw error;
  return data;
}

export async function updateRisk(id, patch) {
  const { error } = await supabase.from("risks").update(patch).eq("id", id);
  if (error) throw error;
}

export async function addComment(riskId, { authorName, authorEmail, content }) {
  const { error } = await supabase.from("comments").insert({
    risk_id: riskId,
    author_name: authorName,
    author_email: authorEmail,
    content,
  });
  if (error) throw error;
}

export async function fetchComments(riskId) {
  const { data, error } = await supabase
    .from("comments")
    .select("*")
    .eq("risk_id", riskId)
    .order("created_at", { ascending: false });
  if (error) throw error;
  return data;
}

export async function fetchTeam() {
  const { data, error } = await supabase
    .from("team_members")
    .select("*")
    .order("name");
  if (error) throw error;
  return data;
}

export async function addTeamMember({ name, email, role }) {
  const { error } = await supabase.from("team_members").insert({ name, email, role });
  if (error) throw error;
}

export async function fetchDashboardStats() {
  const { data, error } = await supabase.from("dashboard_stats").select("*").single();
  if (error) throw error;
  return data;
}

export async function importRisksFromExcel(processName, processCode, filename, rows) {
  // 1. Créer le processus
  const { data: proc, error: procError } = await supabase
    .from("processes")
    .insert({ name: processName, code: processCode, filename })
    .select()
    .single();
  if (procError) throw procError;

  // 2. Parser et insérer les risques
  const risks = parseExcelRows(rows, proc.id, processName);
  if (!risks.length) throw new Error("Aucun risque valide dans le fichier");

  const { error: riskError } = await supabase.from("risks").insert(risks);
  if (riskError) throw riskError;

  return { processId: proc.id, count: risks.length };
}

function parseExcelRows(rows, processId, defaultProcess) {
  const result = [];
  let prevProc = defaultProcess, prevSub = "", prevAct = "";
  let idx = 1;

  rows.forEach((row) => {
    if (!row[4] && !row[20]) return;
    const proc = row[0] || prevProc;
    const sub = row[1] || prevSub;
    const act = row[2] || prevAct;
    if (row[0]) prevProc = row[0];
    if (row[1]) prevSub = row[1];
    if (row[2]) prevAct = row[2];

    const pB = Number(row[8]) || 0;
    const iB = Number(row[9]) || 0;
    const pN = Number(row[16]) || 0;
    const iN = Number(row[17]) || 0;

    const parseDate = (v) => {
      if (!v) return null;
      if (v instanceof Date) return v.toISOString().split("T")[0];
      const d = new Date(v);
      return isNaN(d) ? null : d.toISOString().split("T")[0];
    };

    result.push({
      process_id: processId,
      ref_id: `R-${String(idx++).padStart(3, "0")}`,
      processus: String(proc || "").trim(),
      sous_processus: String(sub || "").trim(),
      activite: String(act || "").trim(),
      risque: String(row[4] || "").replace(/\n/g, " ").trim(),
      cause: String(row[5] || "").trim(),
      impact_type: String(row[6] || "").trim(),
      type_risque: String(row[7] || "").trim(),
      p_brut: pB, i_brut: iB,
      p_net: pN, i_net: iN,
      controle_existant: String(row[11] || "").replace(/\n/g, " ").trim(),
      type_controle: String(row[12] || "").trim(),
      responsable_controle: String(row[13] || "").trim(),
      maturite: String(row[15] || "").trim(),
      option_traitement: String(row[19] || "").trim(),
      plan_action: String(row[20] || "").replace(/\n/g, " ").trim(),
      categorie_pa: String(row[21] || "").trim(),
      responsable: String(row[22] || "").trim(),
      date_impl: parseDate(row[23]),
      date_revue: parseDate(row[24]),
      statut: String(row[25] || "Non débuté").trim() || "Non débuté",
      observations: String(row[26] || "").trim(),
    });
  });
  return result;
}
