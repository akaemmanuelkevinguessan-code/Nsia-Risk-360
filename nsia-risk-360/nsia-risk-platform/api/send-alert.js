// api/send-alert.js
// Vercel Serverless Function — Envoi d'alertes via Microsoft 365 / Outlook
// Dépendances: npm install nodemailer @azure/msal-node

import nodemailer from "nodemailer";

// ─── Configuration Microsoft 365 ───────────────────────────────────────────
// Ces variables sont à définir dans Vercel > Settings > Environment Variables
const {
  MS365_CLIENT_ID,      // Azure App Registration > Application (client) ID
  MS365_CLIENT_SECRET,  // Azure App Registration > Client secret
  MS365_TENANT_ID,      // Azure > Tenant ID
  MS365_SENDER_EMAIL,   // kevin.nguessan@nsiaassurances.com
  SUPABASE_SERVICE_KEY, // Pour sécuriser l'endpoint
} = process.env;

// Obtenir un token OAuth2 Microsoft Graph
async function getMicrosoftToken() {
  const url = `https://login.microsoftonline.com/${MS365_TENANT_ID}/oauth2/v2.0/token`;
  const body = new URLSearchParams({
    client_id: MS365_CLIENT_ID,
    client_secret: MS365_CLIENT_SECRET,
    scope: "https://graph.microsoft.com/.default",
    grant_type: "client_credentials",
  });
  const res = await fetch(url, { method: "POST", body });
  const data = await res.json();
  if (!data.access_token) throw new Error("Token MS365 invalide: " + JSON.stringify(data));
  return data.access_token;
}

// Envoyer via Microsoft Graph API
async function sendViaMicrosoftGraph(token, { to, subject, html }) {
  const url = `https://graph.microsoft.com/v1.0/users/${MS365_SENDER_EMAIL}/sendMail`;
  const body = {
    message: {
      subject,
      body: { contentType: "HTML", content: html },
      toRecipients: to.map((email) => ({
        emailAddress: { address: email },
      })),
    },
    saveToSentItems: true,
  };
  const res = await fetch(url, {
    method: "POST",
    headers: {
      Authorization: `Bearer ${token}`,
      "Content-Type": "application/json",
    },
    body: JSON.stringify(body),
  });
  if (!res.ok) {
    const err = await res.text();
    throw new Error("Graph API error: " + err);
  }
}

// Template HTML de l'email d'alerte
function buildAlertEmail({ risks, customMessage, senderName }) {
  const critCount = risks.filter((r) => r.niveau_brut === "Critique").length;
  const overdueRisks = risks.filter((r) => {
    if (!r.date_impl) return false;
    return new Date(r.date_impl) < new Date();
  });

  const riskRows = risks
    .map((r) => {
      const daysLeft = r.date_impl
        ? Math.round((new Date(r.date_impl) - new Date()) / 86400000)
        : null;
      const urgency =
        daysLeft === null
          ? ""
          : daysLeft < 0
          ? `<span style="color:#dc2626;font-weight:600;">⚠️ En retard de ${Math.abs(daysLeft)}j</span>`
          : daysLeft <= 7
          ? `<span style="color:#dc2626;">🔴 ${daysLeft} jour(s)</span>`
          : `<span style="color:#d97706;">🟡 ${daysLeft} jour(s)</span>`;

      const niveauColor =
        r.niveau_brut === "Critique"
          ? "#dc2626"
          : r.niveau_brut === "Élevé"
          ? "#d97706"
          : "#2563eb";

      return `
        <tr style="border-bottom:1px solid #f1f5f9;">
          <td style="padding:12px 10px;font-size:13px;color:#0f172a;max-width:280px;line-height:1.4;">${r.risque?.slice(0, 100)}${r.risque?.length > 100 ? "…" : ""}</td>
          <td style="padding:12px 10px;text-align:center;">
            <span style="background:${niveauColor}15;color:${niveauColor};padding:3px 10px;border-radius:20px;font-size:11px;font-weight:600;">${r.niveau_brut}</span>
          </td>
          <td style="padding:12px 10px;font-size:12px;color:#374151;">${r.plan_action?.slice(0, 80) || "—"}${(r.plan_action?.length || 0) > 80 ? "…" : ""}</td>
          <td style="padding:12px 10px;font-size:12px;color:#374151;">${r.responsable || "—"}</td>
          <td style="padding:12px 10px;font-size:12px;">${r.date_impl || "—"}</td>
          <td style="padding:12px 10px;">${urgency}</td>
        </tr>`;
    })
    .join("");

  return `
<!DOCTYPE html>
<html lang="fr">
<head><meta charset="UTF-8"><meta name="viewport" content="width=device-width, initial-scale=1.0"></head>
<body style="margin:0;padding:0;background:#f8fafc;font-family:'Segoe UI',Arial,sans-serif;">
  <table width="100%" cellpadding="0" cellspacing="0" style="background:#f8fafc;padding:32px 16px;">
    <tr><td align="center">
      <table width="680" cellpadding="0" cellspacing="0" style="background:#ffffff;border-radius:16px;overflow:hidden;box-shadow:0 4px 24px rgba(0,0,0,0.08);">

        <!-- Header -->
        <tr>
          <td style="background:linear-gradient(135deg,#0f172a 0%,#1e3a5f 100%);padding:32px 40px;text-align:center;">
            <div style="width:52px;height:52px;background:#3b82f6;border-radius:14px;display:inline-flex;align-items:center;justify-content:center;margin-bottom:16px;font-size:26px;">🛡️</div>
            <h1 style="margin:0;color:#ffffff;font-size:22px;font-weight:700;letter-spacing:-0.3px;">NSIA Risk 360</h1>
            <p style="margin:8px 0 0;color:#94a3b8;font-size:13px;">Alerte — Plans d'action à échéance</p>
          </td>
        </tr>

        <!-- Alert summary -->
        <tr>
          <td style="padding:24px 40px 0;">
            <div style="background:#fef2f2;border:1px solid #fecaca;border-radius:10px;padding:16px 20px;margin-bottom:24px;">
              <p style="margin:0;font-size:14px;color:#991b1b;font-weight:600;">
                ⚠️ ${risks.length} plan(s) d'action nécessitent votre attention
                ${overdueRisks.length > 0 ? `· dont ${overdueRisks.length} en retard` : ""}
                ${critCount > 0 ? `· ${critCount} risques critiques` : ""}
              </p>
            </div>
            ${
              customMessage
                ? `<div style="background:#eff6ff;border-left:4px solid #3b82f6;padding:14px 18px;border-radius:0 8px 8px 0;margin-bottom:24px;">
                    <p style="margin:0;font-size:13px;color:#1e40af;font-style:italic;">"${customMessage}"</p>
                    <p style="margin:6px 0 0;font-size:11px;color:#64748b;">— ${senderName || "Direction des Risques, Contrôle et Conformité"}</p>
                  </div>`
                : ""
            }
          </td>
        </tr>

        <!-- Table -->
        <tr>
          <td style="padding:0 40px 24px;">
            <table width="100%" cellpadding="0" cellspacing="0" style="border:1px solid #e2e8f0;border-radius:10px;overflow:hidden;">
              <thead>
                <tr style="background:#f8fafc;">
                  <th style="padding:10px 10px;text-align:left;font-size:11px;color:#64748b;font-weight:600;text-transform:uppercase;letter-spacing:0.05em;">Risque</th>
                  <th style="padding:10px 10px;text-align:center;font-size:11px;color:#64748b;font-weight:600;text-transform:uppercase;">Niveau</th>
                  <th style="padding:10px 10px;text-align:left;font-size:11px;color:#64748b;font-weight:600;text-transform:uppercase;">Plan d'action</th>
                  <th style="padding:10px 10px;text-align:left;font-size:11px;color:#64748b;font-weight:600;text-transform:uppercase;">Responsable</th>
                  <th style="padding:10px 10px;text-align:left;font-size:11px;color:#64748b;font-weight:600;text-transform:uppercase;">Échéance</th>
                  <th style="padding:10px 10px;text-align:left;font-size:11px;color:#64748b;font-weight:600;text-transform:uppercase;">Délai</th>
                </tr>
              </thead>
              <tbody>${riskRows}</tbody>
            </table>
          </td>
        </tr>

        <!-- CTA -->
        <tr>
          <td style="padding:0 40px 32px;text-align:center;">
            <a href="${process.env.NEXT_PUBLIC_APP_URL || "https://nsia-risk.vercel.app"}"
              style="display:inline-block;padding:14px 32px;background:#3b82f6;color:#ffffff;text-decoration:none;border-radius:10px;font-weight:600;font-size:14px;letter-spacing:0.2px;">
              Accéder à la plateforme →
            </a>
            <p style="margin:16px 0 0;font-size:12px;color:#94a3b8;">
              Connexion requise. Contactez ${MS365_SENDER_EMAIL} pour accès.
            </p>
          </td>
        </tr>

        <!-- Footer -->
        <tr>
          <td style="background:#f8fafc;padding:20px 40px;border-top:1px solid #e2e8f0;text-align:center;">
            <p style="margin:0;font-size:11px;color:#94a3b8;">
              NSIA Assurances · Direction des Risques, Contrôle et Conformité<br>
              Cet email a été envoyé automatiquement par NSIA Risk 360. Ne pas répondre directement.
            </p>
          </td>
        </tr>
      </table>
    </td></tr>
  </table>
</body>
</html>`;
}

// ─── Handler principal ──────────────────────────────────────────────────────
export default async function handler(req, res) {
  if (req.method !== "POST") return res.status(405).json({ error: "Method not allowed" });

  const { recipients, risks, customMessage, senderName, apiKey } = req.body;

  // Vérification basique de sécurité
  if (apiKey !== SUPABASE_SERVICE_KEY) {
    return res.status(401).json({ error: "Unauthorized" });
  }

  if (!recipients?.length) return res.status(400).json({ error: "Aucun destinataire" });
  if (!risks?.length) return res.status(400).json({ error: "Aucun risque à notifier" });

  try {
    const token = await getMicrosoftToken();
    const html = buildAlertEmail({ risks, customMessage, senderName });
    const subject = `⚠️ NSIA Risk 360 — ${risks.length} plan(s) d'action à échéance`;

    await sendViaMicrosoftGraph(token, {
      to: recipients,
      subject,
      html,
    });

    return res.status(200).json({
      success: true,
      message: `Email envoyé à ${recipients.length} destinataire(s)`,
      recipients,
    });
  } catch (err) {
    console.error("Email error:", err);
    return res.status(500).json({ error: err.message });
  }
}
