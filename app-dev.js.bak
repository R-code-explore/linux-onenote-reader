// Configuration Microsoft Graph
const CONFIG = {
    clientId: "d44fe278-cee7-44a1-8fe3-1b6dfab2bb7b",
    authority: "https://login.microsoftonline.com/common",
    scopes: ["Notes.ReadWrite.All"],
    graphUrl: "https://graph.microsoft.com/v1.0/me/onenote"
};

// Données de test pour le développement
const MOCK_DATA = {
    notebooks: [
        {
            id: "notebook1",
            displayName: "Notes Personnelles",
            sections: [
                {
                    id: "section1",
                    displayName: "Journal Quotidien",
                    pages: [
                        {
                            id: "page1",
                            title: "Tâches du Jour",
                            content: "<h1>Tâches du Jour</h1><ul><li>Réviser l'API OneNote</li><li>Construire une nouvelle application</li><li>Tester les fonctionnalités</li></ul>"
                        },
                        {
                            id: "page2", 
                            title: "Notes de Réunion",
                            content: "<h1>Notes de Réunion</h1><p>Points de discussion importants :</p><ul><li>Timeline du projet</li><li>Allocation des ressources</li></ul>"
                        }
                    ]
                },
                {
                    id: "section2",
                    displayName: "Idées",
                    pages: [
                        {
                            id: "page3",
                            title: "Améliorations App",
                            content: "<h1>Améliorations App</h1><p>Idées pour améliorer l'application :</p><ul><li>Interface moderne</li><li>Meilleure gestion d'erreurs</li><li>Design responsive</li></ul>"
                        }
                    ]
                }
            ]
        },
        {
            id: "notebook2",
            displayName: "Projets Travail",
            sections: [
                {
                    id: "section3",
                    displayName: "Développement",
                    pages: [
                        {
                            id: "page4",
                            title: "Code Reviews",
                            content: "<h1>Code Reviews</h1><p>Points à vérifier :</p><ul><li>Qualité du code</li><li>Performance</li><li>Sécurité</li></ul>"
                        }
                    ]
                }
            ]
        }
    ]
};

// État de l'application
class AppState {
    constructor() {
        this.isAuthenticated = false;
        this.accessToken = null;
        this.notebooks = [];
        this.currentPage = null;
        this.currentSection = null;
        this.currentNotebook = null;
        this.isEditing = false;
        this.useMockData = true; // Pour le développement
    }

    setAuth(token) {
        this.isAuthenticated = true;
        this.accessToken = token;
        if (typeof Storage !== "undefined") {
            localStorage.setItem('onenote_token', token);
        }
    }

    clearAuth() {
        this.isAuthenticated = false;
        this.accessToken = null;
        if (typeof Storage !== "undefined") {
            localStorage.removeItem('onenote_token');
        }
    }

    loadAuthFromStorage() {
        if (typeof Storage !== "undefined") {
            const token = localStorage.getItem('onenote_token');
            if (token) {
                this.setAuth(token);
                return true;
            }
        }
        return false;
    }
}

// Gestionnaire d'authentification
class AuthManager {
    constructor() {
        this.msalInstance = null;
        this.initMsal();
    }

    initMsal() {
        // Pour cette démo, on utilise directement les données de test
        console.log('Initialisation du gestionnaire d\'authentification (mode démo)');
    }

    async authenticateWithDeviceCode() {
        // Simulation d'authentification pour la démo
        return new Promise((resolve) => {
            setTimeout(() => {
                showToast('Authentification simulée réussie', 'success');
                resolve('demo_token_' + Date.now());
            }, 1000);
        });
    }

    async getTokenSilently() {
        return 'demo_token_12345';
    }
}

// Gestionnaire API OneNote
class OneNoteAPI {
    constructor(authManager) {
        this.authManager = authManager;
    }

    async makeRequest(url, options = {}) {
        // Simulation des réponses API avec délai
        await new Promise(resolve => setTimeout(resolve, 300));
        return this.getMockResponse(url);
    }

    getMockResponse(url) {
        if (url.includes('/notebooks')) {
            return { value: MOCK_DATA.notebooks };
        }
        return { value: [] };
    }

    async getNotebooks() {
        const response = await this.makeRequest(`${CONFIG.graphUrl}/notebooks`);
        return response.value;
    }

    async getSections(notebookId) {
        const notebook = MOCK_DATA.notebooks.find(n => n.id === notebookId);
        return notebook ? notebook.sections : [];
    }

    async getPages(sectionId) {
        for (const notebook of MOCK_DATA.notebooks) {
            const section = notebook.sections.find(s => s.id === sectionId);
            if (section) {
                return section.pages;
            }
        }
        return [];
    }

    async getPageContent(pageId) {
        for (const notebook of MOCK_DATA.notebooks) {
            for (const section of notebook.sections) {
                const page = section.pages.find(p => p.id === pageId);
                if (page) {
                    return page.content;
                }
            }
        }
        return '<p>Page non trouvée</p>';
    }

    async createPage(sectionId, title, content) {
        const newPage = {
            id: `page_${Date.now()}`,
            title: title,
            content: content
        };
        
        // Ajouter aux données de test
        for (const notebook of MOCK_DATA.notebooks) {
            for (const section of notebook.sections) {
                if (section.id === sectionId) {
                    section.pages.push(newPage);
                    break;
                }
            }
        }
        return newPage;
    }

    async updatePage(pageId, content) {
        for (const notebook of MOCK_DATA.notebooks) {
            for (const section of notebook.sections) {
                const page = section.pages.find(p => p.id === pageId);
                if (page) {
                    page.content = content;
                    return page;
                }
            }
        }
        return null;
    }
}

// Gestionnaire d'interface utilisateur
class UIManager {
    constructor() {
        this.elements = {};
        this.initializeElements();
        this.setupEventListeners();
        this.setupTheme();
    }

    initializeElements() {
        this.elements = {
            welcomeScreen: document.getElementById('welcomeScreen'),
            pageDisplay: document.getElementById('pageDisplay'),
            pageEditor: document.getElementById('pageEditor'),
            loadingScreen: document.getElementById('loadingScreen'),
            sidebar: document.getElementById('sidebar'),
            notebooksTree: document.getElementById('notebooksTree'),
            sidebarLoading: document.getElementById('sidebarLoading'),
            pageTitle: document.getElementById('pageTitle'),
            pageContent: document.getElementById('pageContent'),
            breadcrumb: document.getElementById('breadcrumb'),
            authBtn: document.getElementById('authBtn'),
            connectBtn: document.getElementById('connectBtn'),
            createPageBtn: document.getElementById('createPageBtn'),
            editPageBtn: document.getElementById('editPageBtn'),
            backBtn: document.getElementById('backBtn'),
            authModal: document.getElementById('authModal'),
            startAuthBtn: document.getElementById('startAuthBtn'),
            copyCodeBtn: document.getElementById('copyCodeBtn'),
            pageTitleInput: document.getElementById('pageTitleInput'),
            pageContentEditor: document.getElementById('pageContentEditor'),
            savePageBtn: document.getElementById('savePageBtn'),
            cancelEditBtn: document.getElementById('cancelEditBtn'),
            themeToggle: document.getElementById('themeToggle')
        };
    }

    setupEventListeners() {
        // Authentification
        if (this.elements.connectBtn) {
            this.elements.connectBtn.addEventListener('click', (e) => {
                e.preventDefault();
                this.handleConnect();
            });
        }

        if (this.elements.authBtn) {
            this.elements.authBtn.addEventListener('click', (e) => {
                e.preventDefault();
                this.handleAuthClick();
            });
        }

        if (this.elements.startAuthBtn) {
            this.elements.startAuthBtn.addEventListener('click', (e) => {
                e.preventDefault();
                this.startAuthentication();
            });
        }

        if (this.elements.copyCodeBtn) {
            this.elements.copyCodeBtn.addEventListener('click', (e) => {
                e.preventDefault();
                this.copyDeviceCode();
            });
        }

        // Navigation
        if (this.elements.backBtn) {
            this.elements.backBtn.addEventListener('click', (e) => {
                e.preventDefault();
                this.goBack();
            });
        }
        
        // Édition
        if (this.elements.createPageBtn) {
            this.elements.createPageBtn.addEventListener('click', (e) => {
                e.preventDefault();
                this.startPageCreation();
            });
        }

        if (this.elements.editPageBtn) {
            this.elements.editPageBtn.addEventListener('click', (e) => {
                e.preventDefault();
                this.startPageEditing();
            });
        }

        if (this.elements.savePageBtn) {
            this.elements.savePageBtn.addEventListener('click', (e) => {
                e.preventDefault();
                this.savePage();
            });
        }

        if (this.elements.cancelEditBtn) {
            this.elements.cancelEditBtn.addEventListener('click', (e) => {
                e.preventDefault();
                this.cancelEditing();
            });
        }

        // Thème
        if (this.elements.themeToggle) {
            this.elements.themeToggle.addEventListener('click', (e) => {
                e.preventDefault();
                this.toggleTheme();
            });
        }

        // Modal
        const modalBackdrop = this.elements.authModal?.querySelector('.modal-backdrop');
        if (modalBackdrop) {
            modalBackdrop.addEventListener('click', () => this.hideAuthModal());
        }
    }

    setupTheme() {
        let savedTheme = 'light';
        if (typeof Storage !== "undefined") {
            savedTheme = localStorage.getItem('theme') || 'light';
        }
        document.documentElement.setAttribute('data-color-scheme', savedTheme);
        this.updateThemeButton(savedTheme);
    }

    toggleTheme() {
        const currentTheme = document.documentElement.getAttribute('data-color-scheme');
        const newTheme = currentTheme === 'dark' ? 'light' : 'dark';
        document.documentElement.setAttribute('data-color-scheme', newTheme);
        
        if (typeof Storage !== "undefined") {
            localStorage.setItem('theme', newTheme);
        }
        
        this.updateThemeButton(newTheme);
        showToast(`Thème ${newTheme === 'dark' ? 'sombre' : 'clair'} activé`, 'info');
    }

    updateThemeButton(theme) {
        if (this.elements.themeToggle) {
            const icon = theme === 'dark' ? '☀️' : '🌙';
            this.elements.themeToggle.innerHTML = `${icon} Thème`;
        }
    }

    showScreen(screenName) {
        // Cacher tous les écrans
        const screens = ['welcomeScreen', 'pageDisplay', 'pageEditor', 'loadingScreen'];
        screens.forEach(screen => {
            const element = this.elements[screen];
            if (element) {
                element.style.display = 'none';
            }
        });

        // Afficher l'écran demandé
        const targetScreen = this.elements[screenName];
        if (targetScreen) {
            targetScreen.style.display = screenName === 'welcomeScreen' ? 'flex' : 'block';
            if (screenName === 'loadingScreen') {
                targetScreen.style.display = 'flex';
            }
        }
    }

    showLoading(message = 'Chargement...') {
        const loadingMessage = document.getElementById('loadingMessage');
        if (loadingMessage) {
            loadingMessage.textContent = message;
        }
        this.showScreen('loadingScreen');
    }

    hideLoading() {
        if (this.elements.loadingScreen) {
            this.elements.loadingScreen.style.display = 'none';
        }
    }

    handleConnect() {
        this.showAuthModal();
    }

    updateAuthState(isAuthenticated) {
        if (isAuthenticated) {
            if (this.elements.authBtn) {
                this.elements.authBtn.textContent = 'Se déconnecter';
            }
            if (this.elements.createPageBtn) {
                this.elements.createPageBtn.style.display = 'inline-flex';
            }
            if (this.elements.sidebar) {
                this.elements.sidebar.style.display = 'flex';
            }
            this.loadNotebooks();
        } else {
            if (this.elements.authBtn) {
                this.elements.authBtn.textContent = 'Se connecter';
            }
            if (this.elements.createPageBtn) {
                this.elements.createPageBtn.style.display = 'none';
            }
            if (this.elements.editPageBtn) {
                this.elements.editPageBtn.style.display = 'none';
            }
            if (this.elements.sidebar) {
                this.elements.sidebar.style.display = 'none';
            }
            this.showScreen('welcomeScreen');
        }
    }

    async loadNotebooks() {
        try {
            if (this.elements.sidebarLoading) {
                this.elements.sidebarLoading.style.display = 'block';
            }
            if (this.elements.notebooksTree) {
                this.elements.notebooksTree.style.display = 'none';
            }

            const notebooks = await oneNoteAPI.getNotebooks();
            appState.notebooks = notebooks;
            
            this.renderNotebooksTree(notebooks);
            
            if (this.elements.sidebarLoading) {
                this.elements.sidebarLoading.style.display = 'none';
            }
            if (this.elements.notebooksTree) {
                this.elements.notebooksTree.style.display = 'block';
            }
            
            this.showScreen('welcomeScreen');
            
        } catch (error) {
            console.error('Erreur lors du chargement des carnets:', error);
            showToast('Erreur lors du chargement des carnets', 'error');
            
            // Utiliser les données de test en cas d'erreur
            this.renderNotebooksTree(MOCK_DATA.notebooks);
            if (this.elements.sidebarLoading) {
                this.elements.sidebarLoading.style.display = 'none';
            }
            if (this.elements.notebooksTree) {
                this.elements.notebooksTree.style.display = 'block';
            }
        }
    }

    renderNotebooksTree(notebooks) {
        const tree = this.elements.notebooksTree;
        if (!tree) return;
        
        tree.innerHTML = '';

        notebooks.forEach(notebook => {
            const notebookElement = this.createTreeItem(notebook, 'notebook', '📚');
            tree.appendChild(notebookElement);

            if (notebook.sections) {
                const sectionsContainer = this.createTreeChildren();
                notebookElement.appendChild(sectionsContainer);

                notebook.sections.forEach(section => {
                    const sectionElement = this.createTreeItem(section, 'section', '📂');
                    sectionsContainer.appendChild(sectionElement);

                    if (section.pages) {
                        const pagesContainer = this.createTreeChildren();
                        sectionElement.appendChild(pagesContainer);

                        section.pages.forEach(page => {
                            const pageElement = this.createTreeItem(page, 'page', '📄');
                            pagesContainer.appendChild(pageElement);
                        });
                    }
                });
            }
        });
    }

    createTreeItem(item, type, icon) {
        const container = document.createElement('div');
        container.className = 'tree-item';

        const node = document.createElement('div');
        node.className = `tree-node tree-node-${type}`;
        node.innerHTML = `
            <span class="tree-icon">${type !== 'page' ? '▶' : ''}</span>
            <span>${icon} ${item.displayName || item.title}</span>
        `;

        node.addEventListener('click', (e) => {
            e.stopPropagation();
            if (type === 'page') {
                this.selectPage(item, container);
            } else {
                this.toggleTreeItem(container);
            }
        });

        container.appendChild(node);
        return container;
    }

    createTreeChildren() {
        const children = document.createElement('div');
        children.className = 'tree-children';
        return children;
    }

    toggleTreeItem(container) {
        const children = container.querySelector('.tree-children');
        const icon = container.querySelector('.tree-icon');
        
        if (children) {
            const isExpanded = children.classList.contains('expanded');
            children.classList.toggle('expanded');
            if (icon) {
                icon.classList.toggle('expanded');
            }
        }
    }

    async selectPage(page, pageElement) {
        try {
            // Mettre à jour l'état de sélection
            document.querySelectorAll('.tree-node').forEach(node => {
                node.classList.remove('active');
            });
            pageElement.querySelector('.tree-node').classList.add('active');

            this.showLoading('Chargement de la page...');

            const content = await oneNoteAPI.getPageContent(page.id);
            appState.currentPage = page;
            
            if (this.elements.pageTitle) {
                this.elements.pageTitle.textContent = page.title || page.displayName;
            }
            if (this.elements.pageContent) {
                this.elements.pageContent.innerHTML = content;
            }
            if (this.elements.editPageBtn) {
                this.elements.editPageBtn.style.display = 'inline-flex';
            }
            
            this.updateBreadcrumb();
            this.showScreen('pageDisplay');
            
        } catch (error) {
            console.error('Erreur lors du chargement de la page:', error);
            showToast('Erreur lors du chargement de la page', 'error');
            this.hideLoading();
        }
    }

    updateBreadcrumb() {
        const breadcrumb = this.elements.breadcrumb;
        if (!breadcrumb) return;
        
        breadcrumb.innerHTML = '';

        if (appState.currentPage) {
            breadcrumb.innerHTML = `
                <span class="breadcrumb-item">
                    <span class="breadcrumb-link" onclick="uiManager.goToNotebooks()">Carnets</span>
                </span>
                <span class="breadcrumb-item">
                    <span>${appState.currentPage.title}</span>
                </span>
            `;
        }
    }

    goToNotebooks() {
        appState.currentPage = null;
        if (this.elements.editPageBtn) {
            this.elements.editPageBtn.style.display = 'none';
        }
        if (this.elements.breadcrumb) {
            this.elements.breadcrumb.innerHTML = '';
        }
        
        // Déselectionner tous les éléments
        document.querySelectorAll('.tree-node').forEach(node => {
            node.classList.remove('active');
        });
        
        this.showScreen('welcomeScreen');
    }

    goBack() {
        this.goToNotebooks();
    }

    startPageCreation() {
        appState.isEditing = false;
        if (this.elements.pageTitleInput) {
            this.elements.pageTitleInput.value = '';
        }
        if (this.elements.pageContentEditor) {
            this.elements.pageContentEditor.value = '';
        }
        this.showScreen('pageEditor');
    }

    startPageEditing() {
        if (!appState.currentPage) return;
        
        appState.isEditing = true;
        if (this.elements.pageTitleInput) {
            this.elements.pageTitleInput.value = appState.currentPage.title;
        }
        if (this.elements.pageContentEditor) {
            this.elements.pageContentEditor.value = appState.currentPage.content || (this.elements.pageContent ? this.elements.pageContent.innerHTML : '');
        }
        this.showScreen('pageEditor');
    }

    async savePage() {
        try {
            const title = this.elements.pageTitleInput ? this.elements.pageTitleInput.value.trim() : '';
            const content = this.elements.pageContentEditor ? this.elements.pageContentEditor.value.trim() : '';

            if (!title) {
                showToast('Le titre est requis', 'error');
                return;
            }

            this.showLoading('Sauvegarde...');

            if (appState.isEditing && appState.currentPage) {
                // Modifier une page existante
                await oneNoteAPI.updatePage(appState.currentPage.id, content);
                appState.currentPage.title = title;
                appState.currentPage.content = content;
                showToast('Page modifiée avec succès', 'success');
            } else {
                // Créer une nouvelle page
                const firstSection = MOCK_DATA.notebooks[0].sections[0];
                await oneNoteAPI.createPage(firstSection.id, title, content);
                showToast('Page créée avec succès', 'success');
                
                // Recharger l'arbre pour afficher la nouvelle page
                this.loadNotebooks();
            }

            this.cancelEditing();
            
        } catch (error) {
            console.error('Erreur lors de la sauvegarde:', error);
            showToast('Erreur lors de la sauvegarde', 'error');
            this.hideLoading();
        }
    }

    cancelEditing() {
        if (appState.currentPage) {
            this.showScreen('pageDisplay');
        } else {
            this.goToNotebooks();
        }
    }

    showAuthModal() {
        if (this.elements.authModal) {
            this.elements.authModal.classList.remove('hidden');
        }
        const authStep1 = document.getElementById('authStep1');
        const authStep2 = document.getElementById('authStep2');
        if (authStep1) authStep1.style.display = 'block';
        if (authStep2) authStep2.style.display = 'none';
    }

    hideAuthModal() {
        if (this.elements.authModal) {
            this.elements.authModal.classList.add('hidden');
        }
    }

    handleAuthClick() {
        if (appState.isAuthenticated) {
            appState.clearAuth();
            this.updateAuthState(false);
            showToast('Déconnecté avec succès', 'info');
        } else {
            this.showAuthModal();
        }
    }

    async startAuthentication() {
        try {
            this.showLoading('Authentification en cours...');
            const token = await authManager.authenticateWithDeviceCode();
            appState.setAuth(token);
            this.hideAuthModal();
            this.hideLoading();
            this.updateAuthState(true);
            showToast('Connexion réussie', 'success');
        } catch (error) {
            console.error('Erreur d\'authentification:', error);
            showToast('Erreur de connexion', 'error');
            this.hideLoading();
        }
    }

    copyDeviceCode() {
        const codeElement = document.getElementById('deviceCode');
        if (codeElement && navigator.clipboard) {
            const code = codeElement.textContent;
            navigator.clipboard.writeText(code).then(() => {
                showToast('Code copié dans le presse-papiers', 'success');
            }).catch(() => {
                showToast('Impossible de copier le code', 'error');
            });
        } else {
            showToast('Copie non supportée', 'error');
        }
    }
}

// Système de notifications toast
function showToast(message, type = 'info') {
    const container = document.getElementById('toastContainer');
    if (!container) return;
    
    const toast = document.createElement('div');
    toast.className = `toast toast--${type}`;
    toast.innerHTML = `
        <p class="toast-message">${message}</p>
        <button class="toast-close">&times;</button>
    `;

    container.appendChild(toast);

    // Auto-suppression après 5 secondes
    const autoRemove = setTimeout(() => {
        removeToast(toast);
    }, 5000);

    // Bouton de fermeture
    const closeBtn = toast.querySelector('.toast-close');
    if (closeBtn) {
        closeBtn.addEventListener('click', () => {
            clearTimeout(autoRemove);
            removeToast(toast);
        });
    }
}

function removeToast(toast) {
    if (!toast || !toast.parentNode) return;
    
    toast.style.animation = 'slideOut 0.3s ease-in';
    setTimeout(() => {
        if (toast.parentNode) {
            toast.parentNode.removeChild(toast);
        }
    }, 300);
}

// Variables globales
let appState, authManager, oneNoteAPI, uiManager;

// Initialisation de l'application
function initializeApp() {
    try {
        appState = new AppState();
        authManager = new AuthManager();
        oneNoteAPI = new OneNoteAPI(authManager);
        uiManager = new UIManager();

        // Vérifier l'authentification stockée
        if (appState.loadAuthFromStorage()) {
            uiManager.updateAuthState(true);
            showToast('Session restaurée', 'success');
        } else {
            uiManager.updateAuthState(false);
        }

        console.log('OneNote Explorer initialisé avec succès');
        
    } catch (error) {
        console.error('Erreur lors de l\'initialisation:', error);
        showToast('Erreur lors de l\'initialisation de l\'application', 'error');
    }
}

// Style pour l'animation de sortie des toasts
const style = document.createElement('style');
style.textContent = `
    @keyframes slideOut {
        from {
            transform: translateX(0);
            opacity: 1;
        }
        to {
            transform: translateX(100%);
            opacity: 0;
        }
    }
`;
document.head.appendChild(style);

// Démarrage de l'application
document.addEventListener('DOMContentLoaded', initializeApp);