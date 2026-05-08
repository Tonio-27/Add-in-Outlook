'use strict';

// ============================================================
//  SUIVI RÉPONSES MAILS — Escaliers Mauron SA
//  taskpane.js — logique principale
// ============================================================

// ---------- CONFIGURATION ----------
const CONFIG = {
  URGENT_DAYS:    3,
  WAITING_DAYS:   1,
  LOOKBACK_DAYS:  30,
  MAX_MESSAGES:   100,
  SCAN_INTERVAL:  60 * 60 * 1000,   // 1 heure en ms
  STORAGE_KEY:    'mauron_reply_tracker_v1',
};

// ---------- MOTS-CLÉS FRANÇAIS ----------
const KEYWORDS = {
  questions: [
    'peux-tu', 'pourriez-vous', 'pouvez-vous', 'pourrais-tu', 'pourrait-on',
    'peut-on', 'auriez-vous', 'avez-vous', 'est-ce que vous', 'est-ce qu\'il',
    'serait-il possible', 'il serait possible',
  ],
  demandes: [
    "j'aimerais", "j'aurais besoin", 'besoin de', 'demande de', 'merci de',
    "s'il vous plaît", 'svp', 'stp', 'veuillez', 'je souhaite', 'nous souhaitons',
    'je voudrais', 'nous voudrions',
  ],
  metier: [
    'devis', 'prix', 'tarif', 'offre de prix', 'confirmation', 'confirmer',
    'commande', 'livraison', 'délai', 'planning', 'rendez-vous', 'chantier',
    'mesure', 'escalier', 'bois',
  ],
  urgence: [
    'pour demain', 'urgent', 'urgence', 'rapidement', 'dès que possible',
    'asap', "aujourd'hui", 'avant ce soir', 'avant la fin', 'le plus tôt',
  ],
  clarification: [
    'question', 'clarifier', 'préciser', 'expliquer', 'savoir si',
    "c'est possible", 'possible ?', 'possible?', 'renseignement',
  ],
};

// Raisons lisibles pour l'interface
const KEYWORD_LABELS = {
  questions:     '💬 Question directe',
  demandes:      '📋 Demande explicite',
  metier:        '🏗️ Sujet métier',
  urgence:       '⚡ Urgence détectée',
  clarification: '🔎 Demande de clarification',
  question_mark: '❓ Message interrogatif',
};

// ---------- MODÈLES DE RÉPONSE ----------
const TEMPLATES = [
  {
    id:    'will_get_back',
    label: '⏰ Je te reviens avant [date]',
    text:  "Bonjour,\n\nMerci pour ton message. Je te reviens avant le [DATE].\n\nCordialement,\nEscaliers Mauron SA",
  },
  {
    id:    'quote_sent',
    label: '📄 Voici ton devis',
    text:  "Bonjour,\n\nSuite à ta demande, tu trouveras ci-joint ton devis.\n\n[DÉTAILS DU DEVIS]\n\nN'hésite pas à me contacter pour toute question.\n\nCordialement,\nEscaliers Mauron SA",
  },
  {
    id:    'confirmed',
    label: '✅ Confirmé pour [date]',
    text:  "Bonjour,\n\nJe confirme [le rendez-vous / la livraison] pour le [DATE].\n\nCordialement,\nEscaliers Mauron SA",
  },
  {
    id:    'checking',
    label: '🔍 Je vérifierai et te recontacterai',
    text:  "Bonjour,\n\nMerci pour ta demande. Je vais vérifier cela et te recontacterai dans les plus brefs délais.\n\nCordialement,\nEscaliers Mauron SA",
  },
  {
    id:    'more_info',
    label: "ℹ️ J'ai besoin de plus d'infos",
    text:  "Bonjour,\n\nMerci pour ton message. Pour pouvoir te répondre précisément, j'aurais besoin des informations suivantes :\n\n- [INFO 1]\n- [INFO 2]\n\nCordialement,\nEscaliers Mauron SA",
  },
];

// ============================================================
//  STOCKAGE LOCAL
// ============================================================
const Storage = {
  _data: null,

  _load() {
    if (this._data) return this._data;
    try {
      const raw = localStorage.getItem(CONFIG.STORAGE_KEY);
      this._data = raw ? JSON.parse(raw) : { tracked: {}, done: {}, snoozed: {} };
    } catch {
      this._data = { tracked: {}, done: {}, snoozed: {} };
    }
    return this._data;
  },

  _save() {
    localStorage.setItem(CONFIG.STORAGE_KEY, JSON.stringify(this._data));
  },

  trackEmail(email) {
    const d = this._load();
    d.tracked[email.id] = {
      id:           email.id,
      from:         email.from,
      subject:      email.subject,
      preview:      email.preview,
      receivedDate: email.receivedDate,
      keyword:      email.keyword,
      trackedAt:    new Date().toISOString(),
    };
    this._save();
  },

  markDone(emailId) {
    const d = this._load();
    d.done[emailId] = new Date().toISOString();
    delete d.tracked[emailId];
    delete d.snoozed[emailId];
    this._save();
  },

  snooze(emailId, untilISO) {
    const d = this._load();
    d.snoozed[emailId] = untilISO;
    this._save();
  },

  isDone(emailId)    { return !!this._load().done[emailId]; },

  isSnoozed(emailId) {
    const snoozedUntil = this._load().snoozed[emailId];
    return snoozedUntil && new Date(snoozedUntil) > new Date();
  },

  getTracked() { return Object.values(this._load().tracked); },

  clearDoneOlderThan(days) {
    const d = this._load();
    const cutoff = Date.now() - days * 86400000;
    for (const [id, ts] of Object.entries(d.done)) {
      if (new Date(ts).getTime() < cutoff) delete d.done[id];
    }
    this._save();
  },
};

// ============================================================
//  API OUTLOOK REST / GRAPH
// ============================================================
const OutlookAPI = {
  _token: null,

  async getToken() {
    if (this._token) return this._token;
    return new Promise((resolve, reject) => {
      Office.context.mailbox.getCallbackTokenAsync({ isRest: true }, result => {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          this._token = result.value;
          resolve(this._token);
        } else {
          reject(new Error('Impossible d\'obtenir le jeton d\'accès : ' + result.error?.message));
        }
      });
    });
  },

  async _fetch(path) {
    const token = await this.getToken();

    // Essaie Outlook REST v2 en priorité (conçu pour ce jeton)
    const restBase = 'https://outlook.office.com/api/v2.0/me';
    const res = await fetch(restBase + path, {
      headers: { Authorization: `Bearer ${token}`, Accept: 'application/json' },
    });

    if (!res.ok) {
      const err = await res.text();
      throw new Error(`API ${res.status}: ${err.slice(0, 200)}`);
    }
    return res.json();
  },

  async getInboxMessages() {
    const since = new Date(Date.now() - CONFIG.LOOKBACK_DAYS * 86400000).toISOString();
    const path = `/MailFolders/Inbox/Messages` +
      `?$filter=ReceivedDateTime ge ${since}` +
      `&$orderby=ReceivedDateTime desc` +
      `&$top=${CONFIG.MAX_MESSAGES}` +
      `&$select=Id,Subject,From,ReceivedDateTime,BodyPreview,ConversationId`;
    const data = await this._fetch(path);
    return (data.value || []).map(normalizeRestMessage);
  },

  async getSentConversationMap() {
    const since = new Date(Date.now() - CONFIG.LOOKBACK_DAYS * 86400000).toISOString();
    const path = `/MailFolders/SentItems/Messages` +
      `?$filter=SentDateTime ge ${since}` +
      `&$top=200` +
      `&$select=ConversationId,SentDateTime`;
    const data = await this._fetch(path);
    const map = {};
    for (const m of (data.value || [])) {
      const cid = m.ConversationId;
      if (!map[cid] || new Date(m.SentDateTime) > new Date(map[cid])) {
        map[cid] = m.SentDateTime;
      }
    }
    return map;
  },
};

// Normalise un message API vers notre format interne
function normalizeRestMessage(m) {
  return {
    id:             m.Id,
    subject:        m.Subject || '(sans objet)',
    from:           m.From?.EmailAddress?.Name || m.From?.EmailAddress?.Address || 'Inconnu',
    fromEmail:      m.From?.EmailAddress?.Address || '',
    receivedDate:   m.ReceivedDateTime,
    preview:        m.BodyPreview || '',
    conversationId: m.ConversationId,
  };
}

// ============================================================
//  DÉTECTION DES MOTS-CLÉS
// ============================================================
function analyzeEmail(subject, preview) {
  const text = `${subject} ${preview}`.toLowerCase()
    .normalize('NFD').replace(/[̀-ͯ]/g, ''); // enlève accents pour comparaison

  // Point d'interrogation = signal fort
  if (text.includes('?')) {
    return { needsReply: true, keyword: 'question_mark', label: KEYWORD_LABELS.question_mark };
  }

  for (const [category, words] of Object.entries(KEYWORDS)) {
    for (const word of words) {
      const normalized = word.normalize('NFD').replace(/[̀-ͯ]/g, '');
      if (text.includes(normalized)) {
        return { needsReply: true, keyword: category, label: KEYWORD_LABELS[category] };
      }
    }
  }

  return { needsReply: false, keyword: null, label: null };
}

// ============================================================
//  TEMPS RELATIF EN FRANÇAIS
// ============================================================
function timeAgo(dateStr) {
  const ms    = Date.now() - new Date(dateStr).getTime();
  const mins  = Math.floor(ms / 60000);
  const hours = Math.floor(ms / 3600000);
  const days  = Math.floor(ms / 86400000);

  if (mins < 2)   return "À l'instant";
  if (mins < 60)  return `Il y a ${mins} min`;
  if (hours === 1) return 'Il y a 1 heure';
  if (hours < 24) return `Il y a ${hours} heures`;
  if (days === 1) return 'Hier';
  if (days < 7)   return `Il y a ${days} jours`;
  return new Date(dateStr).toLocaleDateString('fr-CH', { day: 'numeric', month: 'short' });
}

function daysOld(dateStr) {
  return Math.floor((Date.now() - new Date(dateStr).getTime()) / 86400000);
}

function urgencyLevel(dateStr) {
  const d = daysOld(dateStr);
  if (d >= CONFIG.URGENT_DAYS)  return 'urgent';
  if (d >= CONFIG.WAITING_DAYS) return 'waiting';
  return 'recent';
}

// ============================================================
//  ÉTAT GLOBAL
// ============================================================
const State = {
  emails:        [],  // liste des emails à afficher
  filter:        'all',
  snoozeEmailId: null,
  replyEmail:    null,
};

// ============================================================
//  RENDU DE L'INTERFACE
// ============================================================
function renderDashboard() {
  const visible = State.emails.filter(e =>
    State.filter === 'all' || urgencyLevel(e.receivedDate) === State.filter
  );

  const groups = { urgent: [], waiting: [], recent: [] };
  for (const e of visible) groups[urgencyLevel(e.receivedDate)].push(e);

  // Compteurs des onglets
  const allCount     = State.emails.length;
  const urgentCount  = State.emails.filter(e => urgencyLevel(e.receivedDate) === 'urgent').length;
  const waitingCount = State.emails.filter(e => urgencyLevel(e.receivedDate) === 'waiting').length;
  const recentCount  = State.emails.filter(e => urgencyLevel(e.receivedDate) === 'recent').length;

  setText('count-all',     allCount);
  setText('count-urgent',  urgentCount);
  setText('count-waiting', waitingCount);
  setText('count-recent',  recentCount);

  for (const level of ['urgent', 'waiting', 'recent']) {
    const groupEl = document.getElementById(`group-${level}`);
    const countEl = document.getElementById(`group-count-${level}`);
    const cardsEl = document.getElementById(`cards-${level}`);

    if (groups[level].length === 0) {
      groupEl.classList.add('hidden');
      continue;
    }

    groupEl.classList.remove('hidden');
    setText(countEl, `${groups[level].length} message${groups[level].length > 1 ? 's' : ''}`);
    cardsEl.innerHTML = '';
    for (const email of groups[level]) {
      cardsEl.appendChild(buildEmailCard(email, level));
    }
  }

  // État vide
  const showEmpty = visible.length === 0;
  toggle('state-empty', showEmpty);
  toggle('email-list',  !showEmpty);
}

function buildEmailCard(email, level) {
  const card = document.createElement('div');
  card.className = `email-card ${level}`;
  card.dataset.id = email.id;

  const senderDisplay = email.from.length > 22
    ? email.from.slice(0, 22) + '…'
    : email.from;

  card.innerHTML = `
    <div class="card-top">
      <span class="card-sender" title="${esc(email.from)}">${esc(senderDisplay)}</span>
      <span class="card-age">${timeAgo(email.receivedDate)}</span>
    </div>
    <div class="card-subject" title="${esc(email.subject)}">"${esc(email.subject)}"</div>
    ${email.keyword ? `<div class="card-keyword-tag">${KEYWORD_LABELS[email.keyword] || email.keyword}</div>` : ''}
    <div class="card-preview">${esc(email.preview)}</div>
    <div class="card-actions">
      <button class="btn-primary btn-sm" data-action="reply">✉️ Répondre</button>
      <button class="btn-ghost btn-sm"   data-action="done">✅ Marqué comme fait</button>
      <button class="btn-ghost btn-sm"   data-action="snooze">⏰ Reporter</button>
    </div>
  `;

  card.querySelectorAll('[data-action]').forEach(btn => {
    btn.addEventListener('click', e => {
      e.stopPropagation();
      handleCardAction(btn.dataset.action, email);
    });
  });

  return card;
}

function handleCardAction(action, email) {
  if (action === 'reply')  openReplyPanel(email);
  if (action === 'done')   markAsDone(email.id);
  if (action === 'snooze') openSnoozePanel(email.id);
}

// ============================================================
//  ACTIONS SUR LES EMAILS
// ============================================================
function markAsDone(emailId) {
  Storage.markDone(emailId);
  State.emails = State.emails.filter(e => e.id !== emailId);
  renderDashboard();
  showToast('✅ Marqué comme fait', 'success');
}

function openSnoozePanel(emailId) {
  State.snoozeEmailId = emailId;

  // Pré-remplir la date personnalisée avec demain matin
  const tomorrow = new Date();
  tomorrow.setDate(tomorrow.getDate() + 1);
  tomorrow.setHours(8, 0, 0, 0);
  const iso = tomorrow.toISOString().slice(0, 16);
  document.getElementById('snooze-custom-date').value = iso;

  toggle('snooze-overlay', true);
}

function closeSnoozePanel() {
  toggle('snooze-overlay', false);
  State.snoozeEmailId = null;
}

function applySnooze(hours) {
  if (!State.snoozeEmailId) return;
  const until = new Date(Date.now() + hours * 3600000);
  Storage.snooze(State.snoozeEmailId, until.toISOString());
  State.emails = State.emails.filter(e => e.id !== State.snoozeEmailId);
  renderDashboard();
  closeSnoozePanel();
  showToast(`⏰ Reporté à ${until.toLocaleString('fr-CH', { hour: '2-digit', minute: '2-digit', day: 'numeric', month: 'short' })}`, 'info');
}

// ============================================================
//  PANNEAU DE RÉPONSE
// ============================================================
function openReplyPanel(email) {
  State.replyEmail = email;

  const panel = document.getElementById('reply-panel');
  panel.querySelector('.reply-from').textContent    = `De : ${email.from}`;
  panel.querySelector('.reply-subject').textContent = `Sujet : ${email.subject}`;

  // Charger les modèles
  const grid = document.getElementById('template-buttons');
  grid.innerHTML = '';
  for (const tpl of TEMPLATES) {
    const btn = document.createElement('button');
    btn.className   = 'template-btn';
    btn.textContent = tpl.label;
    btn.addEventListener('click', () => {
      document.getElementById('reply-text').value = tpl.text;
    });
    grid.appendChild(btn);
  }

  // Vider la zone de texte
  document.getElementById('reply-text').value = '';
  toggle('copy-confirmation', false);
  toggle('reply-overlay', true);
}

function closeReplyPanel() {
  toggle('reply-overlay', false);
  State.replyEmail = null;
}

function copyReplyText() {
  const text = document.getElementById('reply-text').value.trim();
  if (!text) { showToast('⚠️ Aucun texte à copier', 'error'); return; }

  navigator.clipboard.writeText(text).then(() => {
    toggle('copy-confirmation', true);
    setTimeout(() => toggle('copy-confirmation', false), 3000);
  }).catch(() => {
    // Fallback pour Outlook qui peut bloquer clipboard API
    const ta = document.createElement('textarea');
    ta.value = text;
    ta.style.position = 'fixed';
    ta.style.opacity  = '0';
    document.body.appendChild(ta);
    ta.select();
    document.execCommand('copy');
    document.body.removeChild(ta);
    toggle('copy-confirmation', true);
    setTimeout(() => toggle('copy-confirmation', false), 3000);
  });
}

function openEmailInOutlook() {
  if (!State.replyEmail) return;
  try {
    Office.context.mailbox.displayMessageForm(State.replyEmail.id);
    closeReplyPanel();
  } catch {
    showToast('⚠️ Impossible d\'ouvrir l\'email directement', 'error');
  }
}

// ============================================================
//  SCAN DE LA BOÎTE DE RÉCEPTION
// ============================================================
async function scanInbox() {
  setStatus('Scan de la boîte de réception…', true);
  setScanSpinner(true);

  try {
    const [inboxMessages, sentMap] = await Promise.all([
      OutlookAPI.getInboxMessages(),
      OutlookAPI.getSentConversationMap(),
    ]);

    const toTrack = [];

    for (const msg of inboxMessages) {
      // Ignorer si déjà traité ou reporté
      if (Storage.isDone(msg.id))    continue;
      if (Storage.isSnoozed(msg.id)) continue;

      // Vérifier si on a répondu (existe dans envoyés avec date postérieure)
      const sentDate = sentMap[msg.conversationId];
      if (sentDate && new Date(sentDate) > new Date(msg.receivedDate)) continue;

      // Détecter si l'email nécessite une réponse
      const detection = analyzeEmail(msg.subject, msg.preview);
      if (!detection.needsReply) continue;

      toTrack.push({ ...msg, keyword: detection.keyword });
    }

    // Fusionner avec les emails déjà trackés manuellement
    const manuallyTracked = Storage.getTracked();
    const manualIds = new Set(manuallyTracked.map(e => e.id));
    const autoIds   = new Set(toTrack.map(e => e.id));

    // Emails manuels pas dans le scan auto (peuvent être anciens)
    const manualOnly = manuallyTracked.filter(e =>
      !autoIds.has(e.id) && !Storage.isDone(e.id) && !Storage.isSnoozed(e.id)
    );

    State.emails = [
      ...toTrack,
      ...manualOnly.filter(e => !autoIds.has(e.id)),
    ];

    // Trier par date (plus ancien en premier dans urgent)
    State.emails.sort((a, b) => new Date(a.receivedDate) - new Date(b.receivedDate));

    const n = State.emails.length;
    setStatus(`${n} email${n > 1 ? 's' : ''} en attente`, false);
    updateLastUpdate();
    renderDashboard();

    // Alerte sonore si emails urgents
    const urgentCount = State.emails.filter(e => urgencyLevel(e.receivedDate) === 'urgent').length;
    if (urgentCount > 0) {
      showToast(`🔴 ${urgentCount} email${urgentCount > 1 ? 's' : ''} urgent${urgentCount > 1 ? 's' : ''} !`, 'error');
    }

  } catch (err) {
    console.error('Erreur scan:', err);
    // En cas d'échec API, afficher les emails trackés manuellement
    const manual = Storage.getTracked().filter(e =>
      !Storage.isDone(e.id) && !Storage.isSnoozed(e.id)
    );
    State.emails = manual.sort((a, b) => new Date(a.receivedDate) - new Date(b.receivedDate));
    renderDashboard();

    showAPIError(err.message);
    setStatus('Mode hors-ligne (données locales)', false);
  }

  setScanSpinner(false);
}

function showAPIError(msg) {
  const isAuthError = msg.includes('401') || msg.includes('403') || msg.includes('jeton');
  if (isAuthError) {
    setError(
      'Accès non autorisé',
      'Le scan automatique nécessite des permissions supplémentaires. ' +
      'Utilisez le bouton 📬 sur chaque email pour le marquer manuellement.'
    );
  }
}

// ============================================================
//  EMAIL ACTUEL (email ouvert dans Outlook)
// ============================================================
function analyzeCurrentEmail() {
  const item = Office.context.mailbox?.item;
  if (!item) return;

  const subject = item.subject || '';
  const from    = item.from?.displayName || item.from?.emailAddress || 'Expéditeur inconnu';
  const emailId = item.itemId || null;

  // Lire le corps de l'email (texte brut)
  item.body.getAsync(Office.CoercionType.Text, { asyncContext: emailId }, result => {
    if (result.status !== Office.AsyncResultStatus.Succeeded) return;

    const bodyText  = result.value.slice(0, 500);
    const detection = analyzeEmail(subject, bodyText);

    document.getElementById('current-email-from').textContent    = from;
    document.getElementById('current-email-subject').textContent = subject;

    const detEl = document.getElementById('current-email-detection');

    if (detection.needsReply) {
      detEl.textContent = detection.label;
      toggle('current-email-panel', true);

      // Auto-proposer de marquer si pas déjà dans la liste
      const alreadyTracked = State.emails.some(e => e.id === emailId);
      if (!alreadyTracked && emailId) {
        document.getElementById('btn-mark-current').dataset.emailId      = emailId;
        document.getElementById('btn-mark-current').dataset.from         = from;
        document.getElementById('btn-mark-current').dataset.subject      = subject;
        document.getElementById('btn-mark-current').dataset.preview      = bodyText.slice(0, 200);
        document.getElementById('btn-mark-current').dataset.receivedDate = item.dateTimeCreated?.toISOString() || new Date().toISOString();
        document.getElementById('btn-mark-current').dataset.keyword      = detection.keyword;
      }
    } else {
      toggle('current-email-panel', false);
    }
  });
}

function markCurrentEmail() {
  const btn = document.getElementById('btn-mark-current');
  const email = {
    id:           btn.dataset.emailId || `manual_${Date.now()}`,
    from:         btn.dataset.from,
    subject:      btn.dataset.subject,
    preview:      btn.dataset.preview,
    receivedDate: btn.dataset.receivedDate,
    keyword:      btn.dataset.keyword,
  };

  Storage.trackEmail(email);

  // Ajouter à l'état si pas déjà présent
  if (!State.emails.find(e => e.id === email.id)) {
    State.emails.unshift(email);
    State.emails.sort((a, b) => new Date(a.receivedDate) - new Date(b.receivedDate));
  }

  toggle('current-email-panel', false);
  renderDashboard();
  showToast('📬 Email ajouté au suivi', 'success');
}

// ============================================================
//  COMMANDE DEPUIS LE RUBAN (markNeedsReply)
//  Appelée par commands.html via Office.actions
// ============================================================
window.markNeedsReplyFromRibbon = function(event) {
  const item = Office.context.mailbox?.item;
  if (!item) { event?.completed(); return; }

  const from    = item.from?.displayName || item.from?.emailAddress || 'Inconnu';
  const subject = item.subject || '(sans objet)';
  const emailId = item.itemId || `manual_${Date.now()}`;

  item.body.getAsync(Office.CoercionType.Text, {}, result => {
    const bodyText = result.status === Office.AsyncResultStatus.Succeeded
      ? result.value.slice(0, 200) : '';

    const detection = analyzeEmail(subject, bodyText);
    const email = {
      id:           emailId,
      from,
      subject,
      preview:      bodyText,
      receivedDate: item.dateTimeCreated?.toISOString() || new Date().toISOString(),
      keyword:      detection.keyword || 'manual',
    };

    Storage.trackEmail(email);
    showToast('📬 Email ajouté au suivi de réponses', 'success');
    event?.completed();
  });
};

// ============================================================
//  UTILITAIRES UI
// ============================================================
function setStatus(text, loading) {
  setText('status-text', text);
  const list = document.getElementById('state-loading').classList;
  loading ? list.remove('hidden') : list.add('hidden');
}

function setError(title, message) {
  setText('error-title',   title);
  setText('error-message', message);
  toggle('state-error', true);
}

function updateLastUpdate() {
  const el = document.getElementById('last-update');
  if (el) el.textContent = `Mis à jour : ${new Date().toLocaleTimeString('fr-CH', { hour: '2-digit', minute: '2-digit' })}`;
}

function setScanSpinner(on) {
  const btn = document.getElementById('btn-scan');
  if (btn) btn.classList.toggle('spinning', on);
}

function toggle(id, show) {
  const el = typeof id === 'string' ? document.getElementById(id) : id;
  if (!el) return;
  if (show) el.classList.remove('hidden');
  else      el.classList.add('hidden');
}

function setText(id, text) {
  const el = typeof id === 'string' ? document.getElementById(id) : id;
  if (el) el.textContent = String(text);
}

function esc(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function showToast(message, type = 'info', duration = 3500) {
  const container = document.getElementById('toast-container');
  const toast     = document.createElement('div');
  toast.className = `toast ${type}`;
  toast.textContent = message;
  container.appendChild(toast);
  setTimeout(() => {
    toast.style.opacity = '0';
    toast.style.transition = 'opacity .3s';
    setTimeout(() => toast.remove(), 350);
  }, duration);
}

// ============================================================
//  FILTRES & NAVIGATION
// ============================================================
function setupFilterTabs() {
  document.querySelectorAll('.tab').forEach(tab => {
    tab.addEventListener('click', () => {
      document.querySelectorAll('.tab').forEach(t => t.classList.remove('active'));
      tab.classList.add('active');
      State.filter = tab.dataset.filter;
      renderDashboard();
    });
  });
}

// ============================================================
//  INITIALISATION
// ============================================================
Office.onReady(info => {
  if (info.host !== Office.HostType.Outlook) {
    setStatus('Ce complément nécessite Outlook.', false);
    return;
  }

  // Nettoyage des anciens "done" (> 60 jours)
  Storage.clearDoneOlderThan(60);

  // Afficher d'abord les données locales
  const cached = Storage.getTracked().filter(e =>
    !Storage.isDone(e.id) && !Storage.isSnoozed(e.id)
  );
  State.emails = cached;
  if (cached.length > 0) {
    renderDashboard();
    setStatus(`${cached.length} email(s) en attente (cache local)`, false);
  }

  setupFilterTabs();

  // ---- Boutons principaux ----
  document.getElementById('btn-scan').addEventListener('click', scanInbox);
  document.getElementById('btn-retry').addEventListener('click', scanInbox);

  document.getElementById('btn-current-email').addEventListener('click', analyzeCurrentEmail);

  // Boutons email actuel
  document.getElementById('btn-mark-current').addEventListener('click', markCurrentEmail);
  document.getElementById('btn-ignore-current').addEventListener('click', () => {
    toggle('current-email-panel', false);
  });

  // ---- Panneau de réponse ----
  document.getElementById('btn-close-reply').addEventListener('click', closeReplyPanel);
  document.getElementById('reply-overlay').addEventListener('click', e => {
    if (e.target === e.currentTarget) closeReplyPanel();
  });
  document.getElementById('btn-copy-reply').addEventListener('click', copyReplyText);
  document.getElementById('btn-open-reply').addEventListener('click', openEmailInOutlook);

  // ---- Panneau snooze ----
  document.getElementById('btn-close-snooze').addEventListener('click', closeSnoozePanel);
  document.getElementById('snooze-overlay').addEventListener('click', e => {
    if (e.target === e.currentTarget) closeSnoozePanel();
  });
  document.querySelectorAll('.snooze-btn').forEach(btn => {
    btn.addEventListener('click', () => applySnooze(Number(btn.dataset.hours)));
  });
  document.getElementById('btn-snooze-custom').addEventListener('click', () => {
    const val = document.getElementById('snooze-custom-date').value;
    if (!val) return;
    const d = new Date(val);
    Storage.snooze(State.snoozeEmailId, d.toISOString());
    State.emails = State.emails.filter(e => e.id !== State.snoozeEmailId);
    renderDashboard();
    closeSnoozePanel();
    showToast(`⏰ Reporté au ${d.toLocaleString('fr-CH', { day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit' })}`, 'info');
  });

  // Analyser l'email actuellement ouvert au démarrage
  analyzeCurrentEmail();

  // Lancer le scan au démarrage
  scanInbox();

  // Scan automatique toutes les heures
  setInterval(scanInbox, CONFIG.SCAN_INTERVAL);
});
