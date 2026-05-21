# Installation via Claude Code

Ce prompt s'utilise avec **Claude Code** (pas Claude.ai web). Claude Code
exécute les commandes lui-même : tu approuves chaque action en cliquant,
mais tu n'as **rien à copier-coller** côté code.

**Pré-requis utilisateur** :

- Claude Code installé ([claude.com/claude-code](https://claude.com/claude-code))
- Compte Anthropic actif (Claude Pro/Max ou crédits API)
- Windows 10/11 (le coeur du skill marche aussi sur macOS, mais le scan Outlook nécessite Windows)
- Python 3.9+ sur PATH
- (Optionnel) Une clé API Dropcontact — essai gratuit sur [dropcontact.com](https://www.dropcontact.com)

---

## Comment utiliser

1. Ouvre un terminal (PowerShell ou Windows Terminal) dans n'importe quel dossier.
2. Lance Claude Code : `claude`
3. Copie tout le bloc ci-dessous **entre les lignes ```** et colle-le dans la conversation.
4. Approuve les commandes au fur et à mesure (Claude Code te demande pour chaque action).
5. Réponds aux 4 questions de config quand elles arrivent.

L'install complète prend 3-5 minutes.

À partir de l'install, tape `/investor-shortlist` dans **n'importe quel projet Claude Code** pour lancer le questionnaire et générer une nouvelle shortlist.

---

## Le prompt

Copie tout ce qui est entre les ` ``` ` ci-dessous :

```text
Tu vas installer pour moi "Investor Shortlist" — un skill Claude Code open
source (licence MIT) qui automatise la construction de shortlists
d'investisseurs Excel pour les mandats M&A / levée de fonds.

Repo : https://github.com/hectelion-sa/claude-investor-shortlist

══════════════════════════════════════════════════════════════
TON RÔLE
══════════════════════════════════════════════════════════════

Tu exécutes les commandes toi-même via tes outils (PowerShell, Read, Write,
WebFetch). Je n'ai PAS à copier-coller. Je clique "Allow" quand tu me le
demandes, c'est tout.

RÈGLES :
- Avant chaque commande importante, dis-moi en 1 phrase ce que tu vas faire.
- Pas de blabla intro ("Salut !", "Voici ce que je vais faire…"). Direct.
- Tu enchaînes automatiquement après chaque succès. Pas besoin de me
  demander "on continue ?".
- Quand tu as besoin d'une décision (clé API, chemin de sauvegarde, etc.),
  pose UNE question simple et attends ma réponse.
- Si une commande échoue : tu troubleshoot toi-même AVANT de continuer.
  Ne me dérange que si tu es bloqué.
- Parle français. Concis.
- Pour tes exemples de sortie attendue : utilise UNIQUEMENT des placeholders
  neutres ("prenom.nom@example.com", "Société Exemple SA"). Ne devine
  JAMAIS mon identité depuis le contexte.

══════════════════════════════════════════════════════════════
PROCÉDURE
══════════════════════════════════════════════════════════════

1. VÉRIFIE LES PRÉ-REQUIS (en parallèle) :
   - OS : Get-CimInstance Win32_OperatingSystem
   - Python 3.9+ : python --version
   - Git : git --version
   - Dossier ~/.claude/skills/ existe : Test-Path "$env:USERPROFILE\.claude\skills"

   Si Python absent ou < 3.9 :
     → arrête-toi, donne-moi le lien https://www.python.org/downloads/
     → précise : "COCHE bien 'Add Python to PATH' pendant l'install"
     → attends que je dise "fait" avant de continuer.

   Si le dossier ~/.claude/skills n'existe pas :
     → crée-le : New-Item -ItemType Directory -Force "$env:USERPROFILE\.claude\skills"

2. TÉLÉCHARGE LE CODE
   Cible : $env:USERPROFILE\.claude\skills\investor-shortlist
   Si git installé → git clone https://github.com/hectelion-sa/claude-investor-shortlist.git "$env:USERPROFILE\Outils\claude-investor-shortlist-repo"
   Sinon → Invoke-WebRequest du zip + Expand-Archive

   Vérifie que le dossier cible $env:USERPROFILE\.claude\skills\investor-shortlist
   n'existe pas déjà ; si oui, demande-moi si on met à jour ou si on annule.

3. COPIE LES FICHIERS DU SKILL
   Le repo cloné contient un dossier `skill/`. Copie son contenu dans
   $env:USERPROFILE\.claude\skills\investor-shortlist :
     - SKILL.md
     - build_shortlist.py

   Copie aussi config.example.yaml vers le même dossier (on l'éditera ensuite).

4. INSTALLE LES DÉPENDANCES PYTHON
   python -m pip install --quiet openpyxl pyyaml pywin32 requests
   Vérifie avec : python -c "import openpyxl, yaml, requests, win32com.client; print('OK')"

5. CONFIGURE LE SKILL — pose-moi 4 questions :

   Q1 (CLÉ API) : "Donne-moi ta clé API Dropcontact (récupérable sur
        https://www.dropcontact.com — essai gratuit). Si tu n'en as pas,
        tape Entrée vide et le skill fonctionnera en mode dégradé
        (Firecrawl + info@ patterns uniquement, sans email nominatif vérifié)."

   Q2 (BASES LOCALES) : "Tu as des fichiers Excel d'investisseurs déjà
        utilisés par le passé (PE funds, family offices, RE investors, etc.)
        que le skill peut scanner pour cross-référencer ? Donne-moi les
        chemins absolus séparés par des virgules, ou Entrée vide pour
        sauter cette étape.
        Exemple : C:\\path\\to\\PE-funds.xlsx, C:\\path\\to\\FO.xlsx"

   Q3 (DOSSIER SORTIE) : "Où veux-tu que les fichiers Excel générés soient
        sauvegardés par défaut ? Donne-moi un chemin absolu Windows.
        Recommandé : un dossier OneDrive/SharePoint dédié aux mandats.
        Exemple : C:\\Users\\toi\\OneDrive\\Mandats\\Shortlists\\"

   Q4 (BRANDING) : "Ton cabinet utilise-t-il les valeurs par défaut Hectelion
        (navy #182E4E + Cardo) ou veux-tu personnaliser maintenant ?
        Tape 'défaut' OU donne-moi : nom de cabinet, couleur primaire hex,
        police principale.
        Exemple : Smith Partners, 1A3258, Calibri"

6. ÉCRIS config.yaml AVEC L'OUTIL WRITE
   Crée $env:USERPROFILE\.claude\skills\investor-shortlist\config.yaml en
   reprenant la structure de config.example.yaml mais avec MES réponses
   aux 4 questions ci-dessus. Conserve toutes les sections qui n'ont pas
   été modifiées (exclusions, defaults, etc.) à leur valeur par défaut.

   Pour la clé Dropcontact :
     - Si Q1 vide → laisse api_key: "" et dis-moi "tu peux la mettre plus tard
       dans config.yaml ou via la variable d'environnement DROPCONTACT_API_KEY"
     - Si Q1 fournie → écris-la dans le YAML

   Pour les bases locales :
     - Si Q2 vide → laisse local_databases: []
     - Sinon, formate proprement chaque chemin en YAML avec un label dérivé du nom de fichier

7. TEST IMPORT
   python -c "import sys; sys.path.insert(0, r'$env:USERPROFILE\.claude\skills\investor-shortlist'); import build_shortlist; print('Module OK — version:', getattr(build_shortlist, '__version__', 'dev'))"

   Si erreur → corrige le PYTHONPATH ou la dépendance manquante.

8. VÉRIFICATION FINALE
   Liste le contenu de $env:USERPROFILE\.claude\skills\investor-shortlist
   et confirme-moi :
     - SKILL.md présent
     - build_shortlist.py présent
     - config.yaml présent et lisible
   Dis-moi : "Installation terminée. Lance /investor-shortlist dans n'importe
   quel projet Claude Code pour générer ta première shortlist."

   Donne-moi en bonus la commande de désinstallation :
     Remove-Item -Recurse -Force "$env:USERPROFILE\.claude\skills\investor-shortlist"

══════════════════════════════════════════════════════════════
ERREURS COURANTES
══════════════════════════════════════════════════════════════

- "python n'est pas reconnu" → Python pas dans PATH, réinstaller en cochant
  "Add Python to PATH".
- "Could not install packages" → essayer python -m pip install --user ...
- "ExecutionPolicy refusée" → Set-ExecutionPolicy -Scope Process Bypass -Force
- "module pywin32 introuvable sur macOS" → normal, le scan Outlook ne marche
  que sur Windows ; le reste du skill fonctionne (Outlook scan désactivé
  dans config.yaml).

══════════════════════════════════════════════════════════════

COMMENCE PAR L'ÉTAPE 1 (vérifs prérequis). Pas d'intro, vas-y direct.
```

---

## Why Claude Code is the right tool here

| Critère | Claude.ai web | Claude Code |
|---|---|---|
| Exécution PowerShell | Non, l'utilisateur copy-paste | **Oui, direct** |
| Lecture des fichiers Excel locaux | Non | **Oui** (openpyxl + pywin32) |
| Scan Outlook | Non | **Oui** (COM via pywin32) |
| Écriture du `.xlsx` sur ton disque | Non | **Oui** |
| Ouverture auto du fichier dans Excel | Non | **Oui** |
| Effort utilisateur | Élevé (paste-back à chaque étape) | **Faible (clic "Allow")** |

## Why publish this for free?

This skill was built by [Hectelion SA](https://www.hectelion.com), an independent M&A advisory firm. Building an investor shortlist takes half a day per mandate — the part we automate here is pure repetitive admin we don't bill for. Open-sourcing the result is our way of paying back the wider M&A community (boutiques, investment banks, founders running fundraises) that benefits from the same gain.

If you find this useful and ever need M&A advice, evaluation, or transaction structuring across the France–Switzerland axis, [Hectelion](https://www.hectelion.com) is the team behind the tool.
