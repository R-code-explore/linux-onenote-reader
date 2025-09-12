// Configuration Microsoft Graph
const CONFIG = {
    clientId: "d44fe278-cee7-44a1-8fe3-1b6dfab2bb7b",
    authority: "https://login.microsoftonline.com/common",
    scopes: ["Notes.ReadWrite.All"],
    graphUrl: "https://graph.microsoft.com/v1.0/me/onenote",
    redirectUri: window.location.origin
};

// Variables globales
let msalInstance = null;
let currentUser = null;
let isAuthenticated = false;

// Fonction utilitaire pour les notifications
function showNotification(message, type = "info") {
    console.log(`📢 ${type.toUpperCase()}: ${message}`);
    
    const container = document.getElementById('notificationsContainer');
    if (!container) return;
    
    const notification = document.createElement('div');
    notification.className = `notification notification--${type}`;
    notification.innerHTML = `
        <div class="notification-content">
            <span class="notification-icon">
                ${type === 'success' ? '✅' : type === 'error' ? '❌' : type === 'warning' ? '⚠️' : 'ℹ️'}
            </span>
            <span class="notification-message">${message}</span>
        </div>
        <button class="notification-close" onclick="this.parentElement.remove()">×</button>
    `;
    
    container.appendChild(notification);
    
    // Animation d'apparition
    setTimeout(() => notification.classList.add('show'), 100);
    
    // Suppression automatique
    setTimeout(() => {
        notification.classList.remove('show');
        setTimeout(() => notification.remove(), 300);
    }, 5000);
}

// Initialisation MSAL
function initializeMSAL() {
    try {
        console.log("🔄 Initialisation MSAL...");
        
        if (typeof msal === 'undefined') {
            throw new Error("MSAL non chargé");
        }
        
        const msalConfig = {
            auth: {
                clientId: CONFIG.clientId,
                authority: CONFIG.authority,
                redirectUri: CONFIG.redirectUri
            },
            cache: {
                cacheLocation: "localStorage",
                storeAuthStateInCookie: false
            }
        };
        
        msalInstance = new msal.PublicClientApplication(msalConfig);
        
        console.log("✅ MSAL initialisé avec succès");
        return true;
        
    } catch (error) {
        console.error("❌ Erreur initialisation MSAL:", error);
        showNotification("Erreur d'initialisation de l'authentification", "error");
        return false;
    }
}

// Gestion de l'authentification
async function handleAuthentication() {
    try {
        console.log("🔑 Démarrage authentification...");
        showNotification("Connexion à Microsoft en cours...", "info");
        
        const loginRequest = {
            scopes: CONFIG.scopes,
            prompt: "select_account"
        };
        
        const response = await msalInstance.loginPopup(loginRequest);
        
        if (response && response.account) {
            currentUser = response.account;
            isAuthenticated = true;
            
            console.log("✅ Authentification réussie:", currentUser.username);
            showNotification(`Connecté en tant que ${currentUser.name || currentUser.username}`, "success");
            
            updateAuthUI(true);
            await loadUserNotebooks();
            
        } else {
            throw new Error("Aucune réponse d'authentification");
        }
        
    } catch (error) {
        console.error("❌ Erreur authentification:", error);
        
        let errorMessage = "Échec de l'authentification";
        if (error.message.includes("user_cancelled")) {
            errorMessage = "Authentification annulée par l'utilisateur";
        } else if (error.message.includes("interaction_required")) {
            errorMessage = "Interaction utilisateur requise";
        }
        
        showNotification(errorMessage, "error");
        updateAuthUI(false);
    }
}

// Récupération d'un token d'accès
async function getAccessToken() {
    try {
        if (!msalInstance || !isAuthenticated) {
            throw new Error("Non authentifié");
        }
        
        const accounts = msalInstance.getAllAccounts();
        if (accounts.length === 0) {
            throw new Error("Aucun compte trouvé");
        }
        
        const silentRequest = {
            scopes: CONFIG.scopes,
            account: accounts[0]
        };
        
        const response = await msalInstance.acquireTokenSilent(silentRequest);
        return response.accessToken;
        
    } catch (error) {
        console.error("❌ Erreur récupération token:", error);
        
        if (error.name === "InteractionRequiredAuthError") {
            console.log("🔄 Token expiré, nouvelle authentification requise");
            await handleAuthentication();
            return null;
        }
        
        throw error;
    }
}

// Chargement des carnets OneNote
async function loadUserNotebooks() {
    try {
        console.log("📚 Chargement des carnets...");
        showNotification("Chargement de vos carnets OneNote...", "info");
        
        const token = await getAccessToken();
        if (!token) return;
        
        const response = await fetch(`${CONFIG.graphUrl}/notebooks`, {
            headers: {
                'Authorization': `Bearer ${token}`,
                'Content-Type': 'application/json'
            }
        });
        
        if (!response.ok) {
            throw new Error(`Erreur API: ${response.status}`);
        }
        
        const data = await response.json();
        const notebooks = data.value || [];
        
        console.log(`✅ ${notebooks.length} carnets chargés`);
        showNotification(`${notebooks.length} carnets trouvés`, "success");
        
        displayNotebooks(notebooks);
        
    } catch (error) {
        console.error("❌ Erreur chargement carnets:", error);
        showNotification("Erreur lors du chargement des carnets", "error");
    }
}

// Affichage des carnets
function displayNotebooks(notebooks) {
    const tree = document.getElementById('notebooksTree');
    const sidebar = document.getElementById('sidebar');
    const welcomeScreen = document.getElementById('welcomeScreen');
    
    if (!tree) return;
    
    tree.innerHTML = notebooks.map(notebook => `
        <div class="tree-item" data-type="notebook" data-id="${notebook.id}">
            <div class="tree-item-content" onclick="loadSections('${notebook.id}', '${notebook.displayName}')">
                <span class="tree-icon">📓</span>
                <span class="tree-label">${notebook.displayName}</span>
            </div>
        </div>
    `).join('');
    
    // Afficher la sidebar et masquer l'écran d'accueil
    if (sidebar) sidebar.style.display = 'block';
    if (welcomeScreen) welcomeScreen.style.display = 'none';
    
    updateBreadcrumb([{name: 'Mes Carnets', level: 'notebooks'}]);
}

// Chargement des sections
async function loadSections(notebookId, notebookName) {
    try {
        console.log(`📁 Chargement sections du carnet: ${notebookName}`);
        showNotification("Chargement des sections...", "info");
        
        const token = await getAccessToken();
        if (!token) return;
        
        const response = await fetch(`${CONFIG.graphUrl}/notebooks/${notebookId}/sections`, {
            headers: {
                'Authorization': `Bearer ${token}`,
                'Content-Type': 'application/json'
            }
        });
        
        if (!response.ok) {
            throw new Error(`Erreur API: ${response.status}`);
        }
        
        const data = await response.json();
        const sections = data.value || [];
        
        console.log(`✅ ${sections.length} sections chargées`);
        showNotification(`${sections.length} sections trouvées`, "success");
        
        displaySections(sections, notebookName, notebookId);
        
    } catch (error) {
        console.error("❌ Erreur chargement sections:", error);
        showNotification("Erreur lors du chargement des sections", "error");
    }
}

// Affichage des sections
function displaySections(sections, notebookName, notebookId) {
    const tree = document.getElementById('notebooksTree');
    
    if (!tree) return;
    
    tree.innerHTML = sections.map(section => `
        <div class="tree-item" data-type="section" data-id="${section.id}">
            <div class="tree-item-content" onclick="loadPages('${section.id}', '${section.displayName}', '${notebookId}', '${notebookName}')">
                <span class="tree-icon">📁</span>
                <span class="tree-label">${section.displayName}</span>
            </div>
        </div>
    `).join('');
    
    updateBreadcrumb([
        {name: 'Mes Carnets', level: 'notebooks', onclick: 'loadUserNotebooks()'},
        {name: notebookName, level: 'sections'}
    ]);
}

// Chargement des pages
async function loadPages(sectionId, sectionName, notebookId, notebookName) {
    try {
        console.log(`📄 Chargement pages de la section: ${sectionName}`);
        showNotification("Chargement des pages...", "info");
        
        const token = await getAccessToken();
        if (!token) return;
        
        const response = await fetch(`${CONFIG.graphUrl}/sections/${sectionId}/pages`, {
            headers: {
                'Authorization': `Bearer ${token}`,
                'Content-Type': 'application/json'
            }
        });
        
        if (!response.ok) {
            throw new Error(`Erreur API: ${response.status}`);
        }
        
        const data = await response.json();
        const pages = data.value || [];
        
        console.log(`✅ ${pages.length} pages chargées`);
        showNotification(`${pages.length} pages trouvées`, "success");
        
        displayPages(pages, sectionName, sectionId, notebookId, notebookName);
        
    } catch (error) {
        console.error("❌ Erreur chargement pages:", error);
        showNotification("Erreur lors du chargement des pages", "error");
    }
}

// Affichage des pages
function displayPages(pages, sectionName, sectionId, notebookId, notebookName) {
    const tree = document.getElementById('notebooksTree');
    const createPageBtn = document.getElementById('createPageBtn');
    
    if (!tree) return;
    
    tree.innerHTML = pages.map(page => `
        <div class="tree-item" data-type="page" data-id="${page.id}">
            <div class="tree-item-content" onclick="loadPageContent('${page.id}', '${page.title}')">
                <span class="tree-icon">📄</span>
                <span class="tree-label">${page.title}</span>
            </div>
        </div>
    `).join('');
    
    // Afficher le bouton créer page
    if (createPageBtn) createPageBtn.style.display = 'inline-flex';
    
    updateBreadcrumb([
        {name: 'Mes Carnets', level: 'notebooks', onclick: 'loadUserNotebooks()'},
        {name: notebookName, level: 'sections', onclick: `loadSections('${notebookId}', '${notebookName}')`},
        {name: sectionName, level: 'pages'}
    ]);
}

// Chargement du contenu d'une page
async function loadPageContent(pageId, pageTitle) {
    try {
        console.log(`📖 Chargement contenu de la page: ${pageTitle}`);
        showNotification("Chargement du contenu...", "info");
        
        const token = await getAccessToken();
        if (!token) return;
        
        const response = await fetch(`${CONFIG.graphUrl}/pages/${pageId}/content`, {
            headers: {
                'Authorization': `Bearer ${token}`
            }
        });
        
        if (!response.ok) {
            throw new Error(`Erreur API: ${response.status}`);
        }
        
        const content = await response.text();
        
        console.log("✅ Contenu chargé");
        showNotification("Contenu affiché", "success");
        
        displayPageContent(content, pageTitle, pageId);
        
    } catch (error) {
        console.error("❌ Erreur chargement contenu:", error);
        showNotification("Erreur lors du chargement du contenu", "error");
    }
}

// Affichage du contenu d'une page
function displayPageContent(content, title, pageId) {
    const contentArea = document.getElementById('contentArea');
    const pageView = document.getElementById('pageView');
    const welcomeScreen = document.getElementById('welcomeScreen');
    const pageTitle = document.getElementById('pageTitle');
    const pageContentArea = document.getElementById('pageContentArea');
    const editPageBtn = document.getElementById('editPageBtn');
    
    if (!contentArea || !pageView) return;
    
    // Masquer l'écran d'accueil et afficher la vue page
    if (welcomeScreen) welcomeScreen.style.display = 'none';
    pageView.style.display = 'block';
    
    // Mettre à jour le titre et le contenu
    if (pageTitle) pageTitle.textContent = title;
    if (pageContentArea) {
        pageContentArea.innerHTML = cleanOneNoteHTML(content);
    }
    
    // Afficher le bouton modifier
    if (editPageBtn) editPageBtn.style.display = 'inline-flex';
    
    updateBreadcrumb([
        {name: 'Mes Carnets', level: 'notebooks', onclick: 'loadUserNotebooks()'},
        {name: 'Section', level: 'sections'},
        {name: 'Pages', level: 'pages'},
        {name: title, level: 'content'}
    ]);
}

// Nettoyage du HTML OneNote
function cleanOneNoteHTML(rawHTML) {
    const tempDiv = document.createElement('div');
    tempDiv.innerHTML = rawHTML;
    
    // Supprimer les scripts et styles
    const scripts = tempDiv.querySelectorAll('script, style');
    scripts.forEach(el => el.remove());
    
    // Nettoyer les attributs OneNote spécifiques
    const allElements = tempDiv.querySelectorAll('*');
    allElements.forEach(el => {
        const allowedAttrs = ['href', 'src', 'alt', 'title', 'class'];
        const attrs = Array.from(el.attributes);
        attrs.forEach(attr => {
            if (!allowedAttrs.includes(attr.name.toLowerCase()) && 
                !attr.name.startsWith('data-')) {
                el.removeAttribute(attr.name);
            }
        });
    });
    
    return tempDiv.innerHTML;
}

// Mise à jour de l'interface d'authentification
function updateAuthUI(authenticated) {
    const authBtn = document.getElementById('authBtn');
    const welcomeConnectBtn = document.getElementById('welcomeConnectBtn');
    const connectionStatus = document.getElementById('connectionStatus');
    const authStatus = document.getElementById('authStatus');
    
    if (authenticated && currentUser) {
        if (authBtn) {
            authBtn.textContent = `${currentUser.name || currentUser.username} 🔓`;
            authBtn.onclick = logout;
        }
        if (welcomeConnectBtn) {
            welcomeConnectBtn.textContent = "✅ Connecté";
            welcomeConnectBtn.disabled = true;
        }
        if (connectionStatus) {
            connectionStatus.textContent = "🔗 Connecté";
        }
        if (authStatus) {
            const statusIndicator = authStatus.querySelector('.status-indicator');
            if (statusIndicator) {
                statusIndicator.className = 'status-indicator online';
                statusIndicator.querySelector('.status-text').textContent = 'Connecté';
            }
        }
    } else {
        if (authBtn) {
            authBtn.textContent = "Se connecter";
            authBtn.onclick = handleAuthentication;
        }
        if (welcomeConnectBtn) {
            welcomeConnectBtn.textContent = "🔑 Se connecter à Microsoft";
            welcomeConnectBtn.disabled = false;
            welcomeConnectBtn.onclick = handleAuthentication;
        }
        if (connectionStatus) {
            connectionStatus.textContent = "🔌 Déconnecté";
        }
        if (authStatus) {
            const statusIndicator = authStatus.querySelector('.status-indicator');
            if (statusIndicator) {
                statusIndicator.className = 'status-indicator offline';
                statusIndicator.querySelector('.status-text').textContent = 'Non connecté';
            }
        }
    }
}

// Déconnexion
async function logout() {
    try {
        console.log("🚪 Déconnexion...");
        
        if (msalInstance) {
            const accounts = msalInstance.getAllAccounts();
            if (accounts.length > 0) {
                await msalInstance.logoutRedirect({
                    account: accounts[0]
                });
            }
        }
        
        // Nettoyer l'état local
        currentUser = null;
        isAuthenticated = false;
        
        // Réinitialiser l'interface
        updateAuthUI(false);
        
        // Masquer la sidebar et afficher l'écran d'accueil
        const sidebar = document.getElementById('sidebar');
        const welcomeScreen = document.getElementById('welcomeScreen');
        const pageView = document.getElementById('pageView');
        
        if (sidebar) sidebar.style.display = 'none';
        if (welcomeScreen) welcomeScreen.style.display = 'flex';
        if (pageView) pageView.style.display = 'none';
        
        showNotification("Déconnexion réussie", "success");
        
    } catch (error) {
        console.error("❌ Erreur déconnexion:", error);
        showNotification("Erreur lors de la déconnexion", "error");
    }
}

// Mise à jour du breadcrumb
function updateBreadcrumb(items) {
    const breadcrumb = document.getElementById('breadcrumb');
    if (!breadcrumb) return;
    
    breadcrumb.innerHTML = items.map((item, index) => {
        const isLast = index === items.length - 1;
        return `
            <span class="breadcrumb-item ${isLast ? 'active' : ''}" 
                  ${item.onclick ? `onclick="${item.onclick}" style="cursor:pointer;"` : ''}
                  data-level="${item.level}">
                ${item.name}
            </span>
            ${!isLast ? '<span class="breadcrumb-separator">›</span>' : ''}
        `;
    }).join('');
}

// Gestion du thème
function toggleTheme() {
    console.log("🎨 Basculement du thème");
    document.body.classList.toggle('dark-theme');
    const isDark = document.body.classList.contains('dark-theme');
    
    const themeBtn = document.getElementById('themeToggle');
    if (themeBtn) {
        themeBtn.innerHTML = isDark ? '☀️ Clair' : '🌙 Sombre';
    }
    
    localStorage.setItem('theme', isDark ? 'dark' : 'light');
    showNotification(`Thème ${isDark ? 'sombre' : 'clair'} activé`, "success");
}

// Vérification du statut d'authentification au chargement
async function checkAuthStatus() {
    try {
        if (!msalInstance) return false;
        
        const accounts = msalInstance.getAllAccounts();
        if (accounts.length > 0) {
            currentUser = accounts[0];
            isAuthenticated = true;
            
            console.log("✅ Utilisateur déjà connecté:", currentUser.username);
            updateAuthUI(true);
            await loadUserNotebooks();
            
            return true;
        }
        
        return false;
        
    } catch (error) {
        console.error("❌ Erreur vérification auth:", error);
        return false;
    }
}

// Initialisation de l'application
async function initializeApp() {
    console.log("🚀 Initialisation OneNote Explorer");
    
    try {
        // 1. Initialiser MSAL
        if (!initializeMSAL()) {
            throw new Error("Échec initialisation MSAL");
        }
        
        // 2. Configurer les event listeners
        setupEventListeners();
        
        // 3. Restaurer le thème
        const savedTheme = localStorage.getItem('theme');
        if (savedTheme === 'dark') {
            document.body.classList.add('dark-theme');
            const themeBtn = document.getElementById('themeToggle');
            if (themeBtn) themeBtn.innerHTML = '☀️ Clair';
        }
        
        // 4. Vérifier l'authentification existante
        await checkAuthStatus();
        
        console.log("✅ Application initialisée avec succès");
        
    } catch (error) {
        console.error("❌ Erreur initialisation app:", error);
        showNotification("Erreur d'initialisation de l'application", "error");
    }
}

// Configuration des event listeners
function setupEventListeners() {
    console.log("🔧 Configuration des event listeners");
    
    // Bouton thème
    const themeToggle = document.getElementById('themeToggle');
    if (themeToggle) {
        themeToggle.addEventListener('click', toggleTheme);
        console.log("✅ Bouton thème configuré");
    }
    
    // Boutons de connexion
    const authBtn = document.getElementById('authBtn');
    const welcomeConnectBtn = document.getElementById('welcomeConnectBtn');
    
    if (authBtn) {
        authBtn.addEventListener('click', handleAuthentication);
        console.log("✅ Bouton auth principal configuré");
    }
    
    if (welcomeConnectBtn) {
        welcomeConnectBtn.addEventListener('click', handleAuthentication);
        console.log("✅ Bouton welcome connect configuré");
    }
    
    console.log("✅ Event listeners configurés");
}

// Démarrage de l'application au chargement du DOM
document.addEventListener('DOMContentLoaded', function() {
    console.log("📱 DOM chargé, démarrage de l'application...");
    
    // Vérifier que MSAL est disponible
    if (typeof msal === 'undefined') {
        console.error("❌ MSAL non disponible");
        showNotification("Erreur: Bibliothèque d'authentification non chargée", "error");
        return;
    }
    
    console.log("✅ MSAL disponible");
    
    // Initialiser l'application
    initializeApp();
});

// Gestion des erreurs globales
window.addEventListener('error', function(event) {
    console.error('❌ Erreur globale:', event.error);
});

window.addEventListener('unhandledrejection', function(event) {
    console.error('❌ Promesse rejetée:', event.reason);
});