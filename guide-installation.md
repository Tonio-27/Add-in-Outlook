# Guide d'installation — Suivi Réponses Mails
**Escaliers Mauron SA** — Add-in Outlook

---

## Vue d'ensemble

Ce complément Outlook vous alerte lorsque des emails reçus n'ont pas encore été répondus.
Il fonctionne directement dans Outlook (Windows, Mac, Web) sans installation de logiciel supplémentaire.

---

## Étape 1 — Héberger les fichiers

Le complément doit être accessible via une URL **HTTPS**. Voici les options du plus simple au plus avancé.

### Option A : GitHub Pages (recommandé — gratuit)

1. Créez un compte sur [github.com](https://github.com) si vous n'en avez pas
2. Créez un nouveau dépôt public nommé `mauron-outlook-addin`
3. Uploadez les 4 fichiers suivants dans le dépôt :
   - `taskpane.html`
   - `taskpane.css`
   - `taskpane.js`
   - `commands.html`
4. Activez GitHub Pages : **Settings → Pages → Source : main branch**
5. Votre URL sera : `https://VOTRE-NOM.github.io/mauron-outlook-addin/`

### Option B : Serveur local (test uniquement)

Installez Node.js puis :

```bash
npm install -g http-server
cd "D:\Documents\Mauron App\OutlookAddin"
http-server --ssl --cert ./cert.pem --key ./key.pem -p 3000
```

> ⚠️ Outlook requiert HTTPS même en local. Pour générer un certificat auto-signé :
> ```bash
> openssl req -x509 -newkey rsa:4096 -keyout key.pem -out cert.pem -days 365 -nodes
> ```
> Puis acceptez l'exception de sécurité dans votre navigateur.

### Option C : Azure Static Web Apps (production)

1. Connectez-vous au [portail Azure](https://portal.azure.com)
2. Créez une ressource **Static Web Apps**
3. Connectez votre dépôt GitHub ou uploadez les fichiers directement
4. Azure génère automatiquement une URL HTTPS

---

## Étape 2 — Mettre à jour le fichier manifest.xml

Ouvrez `manifest.xml` et remplacez **toutes** les occurrences de `https://YOUR-HOST-URL` par votre URL réelle.

**Exemple avec GitHub Pages :**
```xml
<!-- Avant -->
<SourceLocation DefaultValue="https://YOUR-HOST-URL/taskpane.html"/>

<!-- Après -->
<SourceLocation DefaultValue="https://mauron.github.io/mauron-outlook-addin/taskpane.html"/>
```

Les lignes à modifier sont :
- `<IconUrl>` (×2)
- `<bt:Image>` (×3 icônes)
- `<bt:Url id="Commands.Url">` → URL vers `commands.html`
- `<bt:Url id="Taskpane.Url">` → URL vers `taskpane.html`
- `<SourceLocation>` dans `<FormSettings>`

---

## Étape 3 — Ajouter des icônes (optionnel)

Placez des images PNG dans un dossier `assets/` sur votre hébergement :

| Fichier         | Taille  | Usage                      |
|-----------------|---------|----------------------------|
| `icon-16.png`   | 16×16   | Ruban Outlook (petit)      |
| `icon-32.png`   | 32×32   | Ruban Outlook (moyen)      |
| `icon-64.png`   | 64×64   | Icône principale           |
| `icon-80.png`   | 80×80   | Ruban Outlook (grand)      |
| `icon-128.png`  | 128×128 | Haute résolution           |

> Si vous n'avez pas d'icônes, utilisez n'importe quelle image PNG verte (couleur Mauron #99a924).
> Le complément fonctionne sans icônes personnalisées.

---

## Étape 4 — Installer le complément dans Outlook

### Outlook Web (recommandé pour commencer)

1. Ouvrez [outlook.office.com](https://outlook.office.com)
2. Cliquez sur l'icône ⚙️ **Paramètres** (en haut à droite)
3. Cherchez **"Compléments"** ou allez dans :
   **Afficher tous les paramètres Outlook → Messagerie → Compléments**
4. Cliquez **"Gérer vos compléments"**
5. Cliquez **"Ajouter un complément personnalisé" → "Ajouter à partir d'un fichier"**
6. Sélectionnez le fichier `manifest.xml`
7. Acceptez l'avertissement de sécurité
8. Le complément apparaît dans la liste ✅

### Outlook Desktop (Windows)

1. Ouvrez Outlook
2. Menu **Fichier → Gérer les compléments** (ou **Options → Compléments**)
3. Dans la section **Compléments COM / Office Store**, cliquez le lien
   **"Gérer les compléments"** (s'ouvre dans le navigateur)
4. Suivez les étapes pour Outlook Web ci-dessus (même interface)

### Déploiement pour toute l'organisation (via Admin Center)

1. Connectez-vous au [Centre d'administration Microsoft 365](https://admin.microsoft.com)
2. **Paramètres → Applications intégrées → Charger des applications personnalisées**
3. Choisissez **"Télécharger le fichier manifeste"**
4. Sélectionnez `manifest.xml`
5. Assignez aux utilisateurs concernés
6. Le déploiement prend 12 à 24 heures

---

## Étape 5 — Utiliser le complément

### Accès au tableau de bord

Lors de la lecture d'un email dans Outlook, un nouveau groupe **"Suivi Réponses"**
apparaît dans le ruban avec deux boutons :

| Bouton | Action |
|--------|--------|
| **📥 Tableau de bord** | Ouvre le panneau latéral avec tous les emails en attente |
| **📬 Réponse requise** | Marque immédiatement l'email actuel comme "à répondre" |

### Fonctionnement automatique

Lors de l'ouverture du tableau de bord :
- Scan automatique de la boîte de réception (30 derniers jours)
- Détection des emails sans réponse basée sur les mots-clés français
- Vérification des éléments envoyés pour savoir si vous avez déjà répondu
- Rafraîchissement automatique toutes les heures

### Codes couleur

| Couleur | Signification |
|---------|---------------|
| 🔴 **Rouge** | Urgent — 3 jours ou plus sans réponse |
| 🟡 **Jaune** | En attente — 1 à 2 jours sans réponse |
| 🟢 **Vert** | Récent — moins de 24 heures |

---

## Dépannage

### "Erreur de jeton / accès non autorisé"

Le scan automatique de la boîte de réception nécessite des permissions Exchange.
**Solution** : Utilisez le bouton **📬 Réponse requise** sur chaque email individuellement —
c'est la méthode la plus fiable et ne requiert aucune permission supplémentaire.

### Le complément ne s'affiche pas dans le ruban

1. Vérifiez que l'URL dans `manifest.xml` est correcte et accessible en HTTPS
2. Dans Outlook Web : rafraîchissez la page (Ctrl+F5)
3. Dans Outlook Desktop : redémarrez Outlook

### Les emails ne s'affichent pas dans le tableau de bord

- Vérifiez votre connexion internet
- Cliquez le bouton 🔄 pour relancer le scan
- Si le problème persiste, marquez les emails manuellement avec **📬 Réponse requise**

### Outlook Desktop affiche "Complément non fiable"

Cela arrive si votre hébergement utilise un certificat auto-signé.
Utilisez GitHub Pages ou Azure qui fournissent des certificats valides automatiquement.

---

## Structure des fichiers

```
OutlookAddin/
├── manifest.xml       ← Définition du complément (à modifier avec votre URL)
├── taskpane.html      ← Interface du tableau de bord
├── taskpane.css       ← Styles (charte graphique Mauron)
├── taskpane.js        ← Logique principale + détection mots-clés
├── commands.html      ← Fonctions du ruban (bouton "📬 Réponse requise")
└── assets/            ← Créez ce dossier avec vos icônes PNG
    ├── icon-16.png
    ├── icon-32.png
    ├── icon-64.png
    ├── icon-80.png
    └── icon-128.png
```

---

## Mots-clés détectés (français)

Le complément analyse automatiquement l'objet et le début du corps des emails pour détecter :

- **Questions directes** : peux-tu, pourriez-vous, pouvez-vous, pourrais-tu…
- **Demandes explicites** : j'aimerais, j'aurais besoin, merci de, s'il vous plaît, SVP…
- **Sujets métier** : devis, prix, tarif, confirmation, livraison, délai…
- **Urgence** : urgent, urgence, rapidement, pour demain, dès que possible…
- **Clarification** : question, clarifier, préciser, c'est possible?…
- **Point d'interrogation** : tout email contenant `?` est automatiquement détecté

---

*Version 1.0 — Mai 2026 — Escaliers Mauron SA*
