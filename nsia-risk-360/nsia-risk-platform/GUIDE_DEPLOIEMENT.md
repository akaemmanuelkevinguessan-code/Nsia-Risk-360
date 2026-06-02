# 🛡️ NSIA Risk 360 — Guide de déploiement complet
## Votre plateforme web collaborative de gestion des risques

---

## Ce que vous obtenez

- **URL publique** partageable avec votre équipe (ex: `nsia-risk.vercel.app`)
- **Base de données en temps réel** — chaque changement est visible par tous
- **Import Excel** — chargez vos fiches cartographies directement sur le site
- **Alertes email automatiques** via Microsoft 365 / Outlook
- **100% gratuit** pour un usage équipe (Supabase Free + Vercel Free)
- **Mise en ligne en ~45 minutes**

---

## ÉTAPE 1 — Créer la base de données Supabase (15 min)

### 1.1 Créer un compte
1. Allez sur **https://supabase.com** → cliquer **Start your project**
2. Connexion avec GitHub ou email
3. Cliquer **New project**
4. Remplir :
   - **Organization** : NSIA Assurances (ou votre nom)
   - **Name** : `nsia-risk-360`
   - **Database Password** : choisissez un mot de passe fort (notez-le !)
   - **Region** : West EU (Ireland) — le plus proche de Côte d'Ivoire
5. Cliquer **Create new project** → attendre 2 minutes

### 1.2 Créer les tables
1. Dans Supabase, aller sur **SQL Editor** (menu gauche)
2. Cliquer **New query**
3. Copier-coller le contenu du fichier `supabase/schema.sql`
4. Cliquer **Run** (bouton vert)
5. Vérifier : "Success. No rows returned"

### 1.3 Récupérer vos clés
1. Aller dans **Settings** → **API** (menu gauche)
2. Noter :
   - **Project URL** : `https://xxxxxx.supabase.co` → ce sera `NEXT_PUBLIC_SUPABASE_URL`
   - **anon public key** : `eyJxx...` → ce sera `NEXT_PUBLIC_SUPABASE_ANON_KEY`
   - **service_role key** : `eyJxx...` (secret!) → ce sera `SUPABASE_SERVICE_KEY`

---

## ÉTAPE 2 — Configurer Microsoft 365 pour les emails (15 min)

> ⚠️ Cette étape nécessite d'être administrateur Azure de votre organisation, OU de demander à votre DSI de créer l'application.

### 2.1 Créer une App Registration Azure
1. Aller sur **https://portal.azure.com**
2. Chercher **App registrations** → **New registration**
3. Remplir :
   - **Name** : `NSIA Risk 360 Email`
   - **Supported account types** : Accounts in this organizational directory only
   - **Redirect URI** : laisser vide
4. Cliquer **Register**
5. Noter l'**Application (client) ID** → ce sera `MS365_CLIENT_ID`
6. Noter le **Directory (tenant) ID** → ce sera `MS365_TENANT_ID`

### 2.2 Créer un secret client
1. Dans votre App Registration → **Certificates & secrets**
2. **New client secret** → Description: "NSIA Risk 360" → Expires: 24 months
3. Cliquer **Add**
4. **COPIER IMMÉDIATEMENT** la valeur (elle disparaît après) → ce sera `MS365_CLIENT_SECRET`

### 2.3 Donner les permissions d'envoi d'email
1. Dans votre App Registration → **API permissions**
2. **Add a permission** → **Microsoft Graph** → **Application permissions**
3. Chercher `Mail.Send` → cocher → **Add permissions**
4. Cliquer **Grant admin consent for [votre organisation]** → confirmer
5. Le statut doit passer à ✅ "Granted"

---

## ÉTAPE 3 — Déployer sur Vercel (10 min)

### 3.1 Préparer le code sur GitHub
1. Aller sur **https://github.com** → **New repository**
2. Nom: `nsia-risk-360` → **Create repository**
3. Dans le dossier du projet, ouvrir un terminal et taper :
   ```bash
   git init
   git add .
   git commit -m "NSIA Risk 360 - Initial commit"
   git remote add origin https://github.com/VOTRE_COMPTE/nsia-risk-360.git
   git push -u origin main
   ```

### 3.2 Déployer sur Vercel
1. Aller sur **https://vercel.com** → **Sign up with GitHub**
2. **New Project** → sélectionner `nsia-risk-360`
3. Framework: **Next.js** (détecté automatiquement)
4. **Cliquer sur "Environment Variables"** et ajouter toutes ces variables :

| Variable | Valeur |
|----------|--------|
| `NEXT_PUBLIC_SUPABASE_URL` | https://xxxxxx.supabase.co |
| `NEXT_PUBLIC_SUPABASE_ANON_KEY` | eyJxx... (clé anon) |
| `SUPABASE_SERVICE_KEY` | eyJxx... (clé service_role) |
| `MS365_CLIENT_ID` | votre client ID Azure |
| `MS365_CLIENT_SECRET` | votre secret Azure |
| `MS365_TENANT_ID` | votre tenant ID Azure |
| `MS365_SENDER_EMAIL` | kevin.nguessan@nsiaassurances.com |
| `NEXT_PUBLIC_APP_URL` | https://nsia-risk.vercel.app |

5. Cliquer **Deploy** → attendre 2-3 minutes
6. ✅ Votre site est en ligne !

### 3.3 Personnaliser l'URL (optionnel)
- Dans Vercel → Settings → Domains
- Ajouter un domaine personnalisé comme `risk.nsiaassurances.com` si vous avez un domaine

---

## ÉTAPE 4 — Importer vos données (5 min)

1. Ouvrir votre site (ex: `nsia-risk.vercel.app`)
2. Aller dans **Import Excel** (menu gauche)
3. Renseigner le nom du processus : "PM4 – Gérer le risque et le contrôle"
4. Renseigner le code : "PM4"
5. Cliquer **Choisir un fichier Excel** et sélectionner votre fiche
6. ✅ Les risques apparaissent immédiatement dans le tableau de bord

---

## ÉTAPE 5 — Partager avec l'équipe

### Accès lecture (sans compte)
- Partagez simplement l'URL : `https://nsia-risk.vercel.app`
- Tout collaborateur avec le lien peut consulter le tableau de bord

### Ajouter des membres pour les alertes
1. Dans la plateforme → **Équipe** → **Ajouter un membre**
2. Renseigner nom, email, rôle
3. Les membres apparaissent comme raccourcis dans le module d'alertes

### Envoyer une alerte email
1. Aller dans **Alertes** ou cliquer 📧 sur n'importe quel plan d'action
2. Sélectionner les destinataires (ou cliquer sur les membres de l'équipe)
3. Ajouter un message personnalisé si souhaité
4. Cliquer **Envoyer l'alerte**
5. Un email professionnel est envoyé depuis `kevin.nguessan@nsiaassurances.com`

---

## Structure des fichiers du projet

```
nsia-risk-platform/
├── src/
│   ├── pages/
│   │   └── index.jsx          ← Interface principale (tableau de bord, risques, plans, alertes)
│   └── lib/
│       └── supabase.js        ← Connexion base de données
├── api/
│   └── send-alert.js          ← Envoi d'emails Microsoft 365
├── supabase/
│   └── schema.sql             ← Structure de la base de données
├── package.json               ← Dépendances
└── GUIDE_DEPLOIEMENT.md       ← Ce guide
```

---

## Maintenance et mises à jour

### Ajouter un nouveau processus
→ Aller sur **Import Excel** → charger la nouvelle fiche

### Modifier un risque ou plan d'action
→ Cliquer sur le risque dans le registre → modifier directement

### Ajouter un commentaire sur l'avancement
→ Ouvrir le risque → section "Commentaires" → taper et valider

### Alertes automatiques planifiées (optionnel avancé)
Vous pouvez configurer une alerte automatique hebdomadaire via **Vercel Cron Jobs** :
1. Créer un fichier `api/cron-alerts.js` (copier send-alert.js)
2. Dans `vercel.json` ajouter :
```json
{
  "crons": [{ "path": "/api/cron-alerts", "schedule": "0 8 * * 1" }]
}
```
→ Envoi automatique chaque lundi à 8h00

---

## Support

En cas de problème, contacter votre équipe IT ou consulter :
- Documentation Supabase : https://supabase.com/docs
- Documentation Vercel : https://vercel.com/docs
- Microsoft Graph (email) : https://learn.microsoft.com/graph/api/user-sendmail

---

*NSIA Risk 360 — Plateforme de gestion des risques · Direction des Risques, Contrôle et Conformité*
