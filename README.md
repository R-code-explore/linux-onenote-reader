# OneNote Explorer 🗒️

Une application web moderne pour explorer et gérer vos carnets OneNote via l'API Microsoft Graph.

![OneNote Explorer](https://img.shields.io/badge/OneNote-Explorer-blue?style=for-the-badge&logo=microsoft-onenote)
![Python](https://img.shields.io/badge/Python-3.8+-green?style=for-the-badge&logo=python)
![Flask](https://img.shields.io/badge/Flask-3.0-red?style=for-the-badge&logo=flask)
![Microsoft Graph](https://img.shields.io/badge/Microsoft-Graph_API-orange?style=for-the-badge&logo=microsoft)

## ✨ Fonctionnalités

- 🔐 **Authentification Microsoft** - Connexion sécurisée avec cache de tokens
- 📚 **Navigation intuitive** - Parcours arborescent des carnets → sections → pages
- 📄 **Affichage optimisé** - Rendu HTML propre avec thème moderne
- ➕ **Création de pages** - Éditeur simple pour créer du contenu
- ✏️ **Modification de contenu** - Ajout, modification de texte existant
- 🌙 **Thème sombre/clair** - Interface adaptable
- 📱 **Design responsive** - Fonctionne sur desktop et tablet
- 🔄 **Navigation fluide** - Système de breadcrumbs et historique

## 🎯 Interface

L'application présente une interface moderne avec :
- **Sidebar** : Arbre de navigation des carnets
- **Zone principale** : Affichage du contenu des pages
- **Toolbar** : Actions contextuelles (créer, modifier, thème)
- **Status bar** : Feedback des opérations

## 🚀 Installation Rapide

### Prérequis
- **Python 3.8+** installé sur votre système
- Connexion Internet pour l'authentification Microsoft

### Méthode 1 : Démarrage automatique (Recommandé)

1. **Téléchargez tous les fichiers** dans un dossier :
   ```
   onenote-explorer/
   ├── server.py
   ├── start.py
   ├── requirements.txt
   ├── index.html
   ├── style.css
   └── app.js
   ```

2. **Lancez le script de démarrage** :
   ```bash
   python start.py
   ```
   
   Le script va automatiquement :
   - Vérifier Python
   - Installer les dépendances
   - Démarrer l'application
   - Ouvrir votre navigateur

### Méthode 2 : Installation manuelle

1. **Installez les dépendances** :
   ```bash
   pip install -r requirements.txt
   ```

2. **Lancez le serveur** :
   ```bash
   python server.py
   ```

3. **Ouvrez votre navigateur** sur `http://localhost:5000`

## 📋 Dépendances

```txt
flask==3.0.0          # Serveur web
flask-cors==4.0.0     # Support CORS
msal==1.25.0          # Authentification Microsoft
requests==2.31.0     # Requêtes HTTP
python-dotenv==1.0.0  # Configuration
gunicorn==21.2.0      # Serveur production
```

## 🔑 Configuration Authentification

L'application utilise les identifiants Microsoft Graph pré-configurés :

- **Client ID** : `d44fe278-cee7-44a1-8fe3-1b6dfab2bb7b`
- **Authority** : `https://login.microsoftonline.com/common`
- **Scopes** : `["Notes.ReadWrite.All"]`

> ⚠️ **Note** : Ces identifiants fonctionnent avec des comptes Microsoft personnels et professionnels, mais certaines limitations peuvent s'appliquer selon le type de compte.

## 📖 Guide d'Utilisation

### 1. Première Connexion

1. **Ouvrez l'application** → cliquez sur "Se connecter"
2. **Code d'appareil** affiché → notez le code
3. **Page Microsoft** s'ouvre → saisissez le code
4. **Authentifiez-vous** avec votre compte Microsoft
5. **Autorisez l'accès** à OneNote
6. **Retour automatique** vers l'application

### 2. Navigation

- **Sidebar gauche** : Cliquez pour développer carnets → sections
- **Pages listées** : Cliquez pour afficher le contenu
- **Breadcrumbs** : Navigation rapide vers les niveaux supérieurs
- **Bouton retour** : Retour au niveau précédent

### 3. Création de Pages

1. **Naviguez** vers une section
2. **Cliquez** "➕ Nouvelle Page"
3. **Saisissez** titre et contenu HTML
4. **Validez** → la page apparaît dans OneNote

### 4. Modification de Pages

1. **Ouvrez** une page existante
2. **Cliquez** "✏️ Modifier"
3. **Choisissez** l'action :
   - Ajouter au début
   - Ajouter à la fin  
   - Changer le titre
4. **Saisissez** le nouveau contenu
5. **Validez** → mise à jour immédiate

## 🛠️ Architecture Technique

### Structure des Fichiers

```
onenote-explorer/
├── server.py          # Serveur Flask + API Microsoft Graph
├── start.py            # Script de démarrage automatique
├── requirements.txt    # Dépendances Python
├── index.html         # Interface utilisateur
├── style.css          # Styles et thèmes
├── app.js             # Logique côté client
└── token_cache.json   # Cache tokens (créé automatiquement)
```

### Endpoints API

- `GET /api/auth/status` - Statut authentification
- `POST /api/auth/device-flow` - Initie l'authentification
- `POST /api/auth/token` - Finalise l'authentification
- `GET /api/notebooks` - Liste des carnets
- `GET /api/notebooks/{id}/sections` - Sections d'un carnet
- `GET /api/sections/{id}/pages` - Pages d'une section
- `GET /api/pages/{id}/content` - Contenu d'une page
- `POST /api/sections/{id}/pages` - Crée une page
- `PATCH /api/pages/{id}/content` - Modifie une page

### Sécurité

- ✅ **Tokens chiffrés** dans le cache local
- ✅ **CORS configuré** pour sécurité cross-origin
- ✅ **HTTPS obligatoire** pour l'authentification Microsoft
- ✅ **Validation des entrées** côté serveur
- ✅ **Gestion des erreurs** avec logs sécurisés

## 🐛 Résolution de Problèmes

### Erreurs d'Authentification

**Erreur 40001 / Token invalide** :
- Supprimez `token_cache.json`
- Relancez l'application
- Refaites l'authentification

**"Authentification requise"** :
- Vérifiez votre connexion Internet
- Le compte Microsoft peut avoir des restrictions

### Erreurs de Création/Modification

**"Erreur création page"** :
- Vérifiez que le HTML est valide
- Certains comptes personnels ont des limitations
- Testez avec du contenu simple (`<p>Test</p>`)

**"ETag invalide"** :
- Rechargez la page concernée
- L'erreur disparaît généralement au refresh

### Erreurs de Connexion

**Port 5000 occupé** :
- Modifiez le port dans `server.py` ligne finale
- Ou arrêtez l'autre application utilisant ce port

**Dépendances manquantes** :
- Utilisez `python start.py` pour installation automatique
- Ou installez manuellement : `pip install -r requirements.txt`

## 🔧 Personnalisation

### Modifier l'Apparence

Éditez `style.css` pour personnaliser :
- Couleurs du thème
- Polices et tailles
- Espacements et layouts
- Animations

### Ajouter des Fonctionnalités

Le code est modulaire, vous pouvez facilement :
- Ajouter de nouveaux endpoints dans `server.py`
- Étendre l'interface dans `index.html`
- Améliorer la logique dans `app.js`

## 📊 Comparaison avec l'Ancienne Version

| Fonctionnalité | Ancienne (PyQt6) | Nouvelle (Web) |
|----------------|------------------|----------------|
| Interface | Native desktop | Web moderne |
| Thème | Système seulement | Clair/Sombre |
| Responsive | Non | Oui |
| Performance | Lourde | Légère |
| Maintenance | Difficile | Facile |
| Extensibilité | Limitée | Élevée |
| Cross-platform | Moyenne | Excellente |

## 🚀 Déploiement Production

Pour un déploiement sur serveur :

1. **Utilisez Gunicorn** :
   ```bash
   gunicorn -w 4 -b 0.0.0.0:8000 server:app
   ```

2. **Ou Waitress** (Windows) :
   ```bash
   pip install waitress
   waitress-serve --host=0.0.0.0 --port=8000 server:app
   ```

3. **Avec reverse proxy** (Nginx/Apache recommandé)

## 📄 Licence

Ce projet utilise l'API Microsoft Graph sous licence MIT.
Code source libre pour usage personnel et commercial.

## 🤝 Support

Pour des questions ou problèmes :
1. Vérifiez la section "Résolution de problèmes"
2. Consultez les logs dans la console du serveur
3. Testez avec Microsoft Graph Explorer pour isoler les problèmes API

---

**Créé avec ❤️ pour simplifier l'usage de OneNote**

*Application moderne, sécurisée et extensible pour la gestion de vos notes.*