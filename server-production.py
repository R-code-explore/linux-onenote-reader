"""
OneNote Explorer - Serveur Flask PRODUCTION
Version avec authentification Microsoft Graph réelle (pas de simulation)
"""

from flask import Flask, render_template, request, jsonify, send_from_directory
from flask_cors import CORS
import os
import json
import requests
import msal
from datetime import datetime, timedelta
import logging
from functools import wraps

# Configuration logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

app = Flask(__name__, static_folder='.', template_folder='.')
CORS(app, origins=["http://localhost:5000", "http://127.0.0.1:5000"])

# Configuration Microsoft Graph - PRODUCTION
CONFIG = {
    'CLIENT_ID': "d44fe278-cee7-44a1-8fe3-1b6dfab2bb7b",
    'AUTHORITY': "https://login.microsoftonline.com/common",
    'SCOPES': ["Notes.ReadWrite.All"],
    'GRAPH_URL': "https://graph.microsoft.com/v1.0/me/onenote"
}

# ⭐ MODE PRODUCTION - PAS DE SIMULATION
ENABLE_MOCK_MODE = False

CACHE_FILE = "token_cache.json"

class OneNoteAPI:
    def __init__(self):
        self.token_cache = self._load_cache()
        self.app = msal.PublicClientApplication(
            CONFIG['CLIENT_ID'],
            authority=CONFIG['AUTHORITY'],
            token_cache=self.token_cache
        )
        logger.info("🚀 OneNoteAPI initialisé en MODE PRODUCTION")
        
    def _load_cache(self):
        """Charge le cache des tokens"""
        cache = msal.SerializableTokenCache()
        if os.path.exists(CACHE_FILE):
            try:
                with open(CACHE_FILE, 'r', encoding='utf-8') as f:
                    cache.deserialize(f.read())
                logger.info("✅ Cache token chargé")
            except Exception as e:
                logger.error(f"❌ Erreur chargement cache: {e}")
        return cache
    
    def _save_cache(self):
        """Sauvegarde le cache des tokens"""
        if self.token_cache.has_state_changed:
            try:
                with open(CACHE_FILE, 'w', encoding='utf-8') as f:
                    f.write(self.token_cache.serialize())
                logger.info("✅ Cache token sauvegardé")
            except Exception as e:
                logger.error(f"❌ Erreur sauvegarde cache: {e}")
    
    def get_token(self):
        """Obtient un token d'authentification valide"""
        accounts = self.app.get_accounts()
        if accounts:
            result = self.app.acquire_token_silent(CONFIG['SCOPES'], account=accounts[0])
            if result and "access_token" in result:
                self._save_cache()
                logger.info("✅ Token obtenu depuis le cache")
                return result["access_token"]
            else:
                logger.warning("⚠️ Token silencieux échoué, réauthentification requise")
        
        logger.warning("❌ Aucun token valide disponible")
        return None
    
    def initiate_device_flow(self):
        """Initie le flux d'authentification par code d'appareil"""
        try:
            flow = self.app.initiate_device_flow(scopes=CONFIG['SCOPES'])
            if "user_code" not in flow:
                raise Exception("Échec initialisation device flow")
            
            logger.info(f"🔑 Device flow initié - Code: {flow['user_code']}")
            return flow
        except Exception as e:
            logger.error(f"❌ Erreur device flow: {e}")
            raise
    
    def acquire_token_by_device_flow(self, flow):
        """Complète l'authentification par code d'appareil"""
        try:
            result = self.app.acquire_token_by_device_flow(flow)
            if "access_token" in result:
                self._save_cache()
                logger.info(f"✅ Authentification réussie pour: {result.get('account', {}).get('username', 'Utilisateur')}")
                return result["access_token"]
            else:
                error_desc = result.get('error_description', 'Erreur inconnue')
                logger.error(f"❌ Authentification échouée: {error_desc}")
                raise Exception(f"Authentification échouée: {error_desc}")
        except Exception as e:
            logger.error(f"❌ Erreur acquire_token_by_device_flow: {e}")
            raise
    
    def _auth_headers(self):
        """Headers d'authentification pour les requêtes API"""
        token = self.get_token()
        if not token:
            raise Exception("Token d'authentification manquant - reconnexion requise")
        return {"Authorization": f"Bearer {token}"}
    
    def make_graph_request(self, method, url, **kwargs):
        """Effectue une requête vers Microsoft Graph avec gestion d'erreurs complète"""
        try:
            headers = self._auth_headers()
            if 'headers' in kwargs:
                headers.update(kwargs['headers'])
            kwargs['headers'] = headers
            
            logger.info(f"📡 {method} {url}")
            response = requests.request(method, url, timeout=30, **kwargs)
            
            logger.info(f"📡 Response: {response.status_code}")
            
            if response.status_code == 401:
                logger.error("❌ Token expiré ou invalide")
                raise Exception("Token expiré - réauthentification nécessaire")
            elif response.status_code == 403:
                logger.error("❌ Accès refusé - permissions insuffisantes")
                raise Exception("Accès refusé - vérifiez les permissions OneNote")
            elif response.status_code == 404:
                logger.error("❌ Ressource non trouvée")
                raise Exception("Ressource OneNote non trouvée")
            elif response.status_code == 429:
                logger.error("❌ Trop de requêtes - limite atteinte")
                raise Exception("Limite de requêtes atteinte - réessayez plus tard")
            elif response.status_code >= 400:
                logger.error(f"❌ Erreur HTTP {response.status_code}: {response.text}")
                raise Exception(f"Erreur API: {response.status_code}")
            
            # Succès - parser la réponse
            if response.text:
                return response.json()
            return None
            
        except requests.exceptions.Timeout:
            logger.error("❌ Timeout de la requête")
            raise Exception("Délai d'attente dépassé")
        except requests.exceptions.ConnectionError:
            logger.error("❌ Erreur de connexion")
            raise Exception("Erreur de connexion Internet")
        except Exception as e:
            logger.error(f"❌ Erreur requête Graph: {e}")
            raise
    
    def get_notebooks(self):
        """Récupère la liste des carnets OneNote"""
        url = f"{CONFIG['GRAPH_URL']}/notebooks"
        data = self.make_graph_request('GET', url)
        notebooks = data.get('value', [])
        logger.info(f"✅ {len(notebooks)} carnets trouvés")
        return notebooks
    
    def get_sections(self, notebook_id):
        """Récupère les sections d'un carnet"""
        url = f"{CONFIG['GRAPH_URL']}/notebooks/{notebook_id}/sections"
        data = self.make_graph_request('GET', url)
        sections = data.get('value', [])
        logger.info(f"✅ {len(sections)} sections trouvées")
        return sections
    
    def get_pages(self, section_id):
        """Récupère les pages d'une section"""
        url = f"{CONFIG['GRAPH_URL']}/sections/{section_id}/pages"
        data = self.make_graph_request('GET', url)
        pages = data.get('value', [])
        logger.info(f"✅ {len(pages)} pages trouvées")
        return pages
    
    def get_page_content(self, page_id):
        """Récupère le contenu HTML d'une page"""
        url = f"{CONFIG['GRAPH_URL']}/pages/{page_id}/content"
        try:
            headers = self._auth_headers()
            response = requests.get(url, headers=headers, timeout=30)
            
            if response.status_code == 401:
                raise Exception("Token expiré")
            elif response.status_code != 200:
                raise Exception(f"Erreur {response.status_code}")
                
            logger.info(f"✅ Contenu page récupéré ({len(response.text)} caractères)")
            return response.text
        except Exception as e:
            logger.error(f"❌ Erreur récupération contenu page: {e}")
            raise
    
    def create_page(self, section_id, title, content_html):
        """Crée une nouvelle page dans OneNote"""
        url = f"{CONFIG['GRAPH_URL']}/sections/{section_id}/pages"
        
        # Structure HTML complète requise par OneNote
        html_document = f"""<!DOCTYPE html>
<html>
<head>
    <title>{title}</title>
    <meta name="created" content="{datetime.now().isoformat()}" />
</head>
<body>
    <div>
        {content_html}
    </div>
</body>
</html>"""
        
        try:
            headers = self._auth_headers()
            headers['Content-Type'] = 'text/html'
            
            response = requests.post(url, headers=headers, data=html_document.encode('utf-8'), timeout=30)
            
            if response.status_code in [200, 201]:
                result = response.json()
                logger.info(f"✅ Page créée: {result.get('title', title)}")
                return result
            else:
                logger.error(f"❌ Échec création page: {response.status_code} - {response.text}")
                raise Exception(f"Échec création: {response.status_code}")
                
        except Exception as e:
            logger.error(f"❌ Erreur création page: {e}")
            raise
    
    def get_page_metadata(self, page_id):
        """Récupère les métadonnées d'une page"""
        url = f"{CONFIG['GRAPH_URL']}/pages/{page_id}"
        return self.make_graph_request('GET', url)
    
    def update_page_content(self, page_id, operations):
        """Met à jour le contenu d'une page via PATCH"""
        url = f"{CONFIG['GRAPH_URL']}/pages/{page_id}/content"
        
        try:
            # Récupération de l'ETag pour la concurrence optimiste
            metadata = self.get_page_metadata(page_id)
            etag = metadata.get('eTag') or metadata.get('@odata.etag')
            
            headers = self._auth_headers()
            headers['Content-Type'] = 'application/json'
            
            # ETag requis pour les modifications
            if etag:
                # Nettoyer le format ETag si nécessaire
                if etag.startswith('W/'):
                    if not etag.startswith('W/"') or not etag.endswith('"'):
                        clean_etag = etag.replace('W/', '').strip('"')
                        etag = f'W/"{clean_etag}"'
                else:
                    if not etag.startswith('"') or not etag.endswith('"'):
                        etag = f'"{etag.strip('"')}"'
                
                headers['If-Match'] = etag
                logger.info(f"🔄 ETag pour PATCH: {etag}")
            
            response = requests.patch(url, headers=headers, data=json.dumps(operations), timeout=30)
            
            if response.status_code == 204:
                logger.info("✅ Page mise à jour avec succès")
                return True
            else:
                logger.error(f"❌ Échec mise à jour: {response.status_code} - {response.text}")
                raise Exception(f"Échec mise à jour: {response.status_code}")
                
        except Exception as e:
            logger.error(f"❌ Erreur mise à jour page: {e}")
            raise

# Instance globale de l'API
onenote_api = OneNoteAPI()

def require_auth(f):
    """Décorateur pour vérifier l'authentification"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        try:
            token = onenote_api.get_token()
            if not token:
                return jsonify({
                    'error': 'Authentification requise', 
                    'code': 'AUTH_REQUIRED',
                    'message': 'Veuillez vous reconnecter'
                }), 401
            return f(*args, **kwargs)
        except Exception as e:
            return jsonify({
                'error': str(e), 
                'code': 'AUTH_ERROR',
                'message': 'Erreur d\'authentification'
            }), 401
    return decorated_function

# Routes de l'application

@app.route('/')
def index():
    """Page principale de l'application"""
    return send_from_directory('.', 'index.html')

@app.route('/<path:filename>')
def serve_static(filename):
    """Sert les fichiers statiques"""
    if filename == 'app.js':
        # Servir la version production du JavaScript
        return send_from_directory('.', 'app-production.js')
    return send_from_directory('.', filename)

@app.route('/api/auth/device-flow', methods=['POST'])
def initiate_auth():
    """Initie le flux d'authentification Microsoft"""
    try:
        flow = onenote_api.initiate_device_flow()
        logger.info(f"🔑 Device flow initié pour client")
        
        return jsonify({
            'verification_uri': flow['verification_uri'],
            'user_code': flow['user_code'],
            'message': flow['message'],
            'device_code': flow['device_code'],
            'expires_in': flow.get('expires_in', 900),
            'interval': flow.get('interval', 5)
        })
    except Exception as e:
        logger.error(f"❌ Erreur device flow: {e}")
        return jsonify({
            'error': str(e),
            'code': 'DEVICE_FLOW_ERROR'
        }), 500

@app.route('/api/auth/token', methods=['POST'])
def acquire_token():
    """Complète l'authentification par code d'appareil"""
    try:
        data = request.json
        flow = data.get('flow')
        
        if not flow:
            return jsonify({
                'error': 'Flow data manquant',
                'code': 'MISSING_FLOW'
            }), 400
        
        token = onenote_api.acquire_token_by_device_flow(flow)
        
        logger.info("✅ Token acquis avec succès")
        return jsonify({
            'success': True, 
            'message': 'Authentification réussie',
            'token_preview': token[:20] + '...' if token else None
        })
        
    except Exception as e:
        logger.error(f"❌ Erreur acquire token: {e}")
        return jsonify({
            'error': str(e),
            'code': 'TOKEN_ACQUISITION_ERROR'
        }), 400

@app.route('/api/auth/status')
def auth_status():
    """Vérifie le statut d'authentification"""
    try:
        token = onenote_api.get_token()
        is_authenticated = bool(token)
        
        response_data = {'authenticated': is_authenticated}
        
        if is_authenticated:
            # Ajouter des infos utilisateur si disponible
            accounts = onenote_api.app.get_accounts()
            if accounts:
                account = accounts[0]
                response_data['user'] = {
                    'username': account.get('username'),
                    'name': account.get('name'),
                    'environment': account.get('environment')
                }
        
        return jsonify(response_data)
        
    except Exception as e:
        logger.error(f"❌ Erreur status auth: {e}")
        return jsonify({
            'authenticated': False, 
            'error': str(e)
        })

@app.route('/api/notebooks')
@require_auth
def get_notebooks():
    """Récupère la liste des carnets OneNote"""
    try:
        notebooks = onenote_api.get_notebooks()
        return jsonify(notebooks)
    except Exception as e:
        logger.error(f"❌ Erreur get_notebooks: {e}")
        return jsonify({
            'error': str(e),
            'code': 'NOTEBOOKS_ERROR'
        }), 500

@app.route('/api/notebooks/<notebook_id>/sections')
@require_auth
def get_sections(notebook_id):
    """Récupère les sections d'un carnet"""
    try:
        sections = onenote_api.get_sections(notebook_id)
        return jsonify(sections)
    except Exception as e:
        logger.error(f"❌ Erreur get_sections: {e}")
        return jsonify({
            'error': str(e),
            'code': 'SECTIONS_ERROR'
        }), 500

@app.route('/api/sections/<section_id>/pages')
@require_auth
def get_pages(section_id):
    """Récupère les pages d'une section"""
    try:
        pages = onenote_api.get_pages(section_id)
        return jsonify(pages)
    except Exception as e:
        logger.error(f"❌ Erreur get_pages: {e}")
        return jsonify({
            'error': str(e),
            'code': 'PAGES_ERROR'
        }), 500

@app.route('/api/pages/<page_id>/content')
@require_auth
def get_page_content(page_id):
    """Récupère le contenu HTML d'une page"""
    try:
        content = onenote_api.get_page_content(page_id)
        return jsonify({'content': content})
    except Exception as e:
        logger.error(f"❌ Erreur get_page_content: {e}")
        return jsonify({
            'error': str(e),
            'code': 'CONTENT_ERROR'
        }), 500

@app.route('/api/sections/<section_id>/pages', methods=['POST'])
@require_auth
def create_page(section_id):
    """Crée une nouvelle page dans OneNote"""
    try:
        data = request.json
        title = data.get('title', 'Nouvelle page')
        content = data.get('content', '<p>Contenu de la page...</p>')
        
        result = onenote_api.create_page(section_id, title, content)
        return jsonify(result)
    except Exception as e:
        logger.error(f"❌ Erreur create_page: {e}")
        return jsonify({
            'error': str(e),
            'code': 'CREATE_ERROR'
        }), 500

@app.route('/api/pages/<page_id>/content', methods=['PATCH'])
@require_auth
def update_page(page_id):
    """Met à jour le contenu d'une page"""
    try:
        operations = request.json
        result = onenote_api.update_page_content(page_id, operations)
        return jsonify({'success': result})
    except Exception as e:
        logger.error(f"❌ Erreur update_page: {e}")
        return jsonify({
            'error': str(e),
            'code': 'UPDATE_ERROR'
        }), 500

@app.route('/api/health')
def health():
    """Point de santé de l'API"""
    return jsonify({
        'status': 'healthy',
        'mode': 'production',
        'timestamp': datetime.now().isoformat(),
        'version': '2.0.0',
        'mock_mode': ENABLE_MOCK_MODE,
        'auth_available': True
    })

# Gestion des erreurs globales
@app.errorhandler(404)
def not_found(error):
    return jsonify({
        'error': 'Endpoint non trouvé',
        'code': 'NOT_FOUND'
    }), 404

@app.errorhandler(500)
def internal_error(error):
    logger.error(f"❌ Erreur interne serveur: {error}")
    return jsonify({
        'error': 'Erreur interne du serveur',
        'code': 'INTERNAL_ERROR'
    }), 500

if __name__ == '__main__':
    print("=" * 60)
    print("🚀 OneNote Explorer - SERVEUR PRODUCTION")
    print("=" * 60)
    print("📱 Application web: http://localhost:5000")
    print("🔑 Authentification Microsoft Graph: ACTIVÉE")
    print("🌐 API OneNote: PRODUCTION")
    print("📊 Health check: http://localhost:5000/api/health")
    print("=" * 60)
    print("⚠️  IMPORTANT: Authentification Microsoft requise")
    print("📋 Étapes:")
    print("1. Ouvrez http://localhost:5000 dans votre navigateur")
    print("2. Cliquez 'Se connecter'")
    print("3. Suivez l'authentification Microsoft")
    print("4. Explorez vos carnets OneNote !")
    print("=" * 60)
    
    app.run(debug=False, host='0.0.0.0', port=5000)