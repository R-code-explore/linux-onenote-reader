"""
OneNote Explorer - Serveur Flask
Application moderne pour explorer et gérer OneNote via Microsoft Graph API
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

app = Flask(__name__, static_folder='static', template_folder='templates')
CORS(app)

# Configuration Microsoft Graph
CONFIG = {
    'CLIENT_ID': "d44fe278-cee7-44a1-8fe3-1b6dfab2bb7b",
    'AUTHORITY': "https://login.microsoftonline.com/common",
    'SCOPES': ["Notes.ReadWrite.All"],
    'GRAPH_URL': "https://graph.microsoft.com/v1.0/me/onenote"
}

CACHE_FILE = "token_cache.json"

class OneNoteAPI:
    def __init__(self):
        self.token_cache = self._load_cache()
        self.app = msal.PublicClientApplication(
            CONFIG['CLIENT_ID'],
            authority=CONFIG['AUTHORITY'],
            token_cache=self.token_cache
        )
        
    def _load_cache(self):
        """Charge le cache des tokens"""
        cache = msal.SerializableTokenCache()
        if os.path.exists(CACHE_FILE):
            try:
                with open(CACHE_FILE, 'r') as f:
                    cache.deserialize(f.read())
            except Exception as e:
                logger.error(f"Erreur chargement cache: {e}")
        return cache
    
    def _save_cache(self):
        """Sauvegarde le cache des tokens"""
        if self.token_cache.has_state_changed:
            try:
                with open(CACHE_FILE, 'w') as f:
                    f.write(self.token_cache.serialize())
            except Exception as e:
                logger.error(f"Erreur sauvegarde cache: {e}")
    
    def get_token(self):
        """Obtient un token d'authentification"""
        accounts = self.app.get_accounts()
        if accounts:
            result = self.app.acquire_token_silent(CONFIG['SCOPES'], account=accounts[0])
            if result and "access_token" in result:
                self._save_cache()
                return result["access_token"]
        
        # Token expiré ou inexistant
        return None
    
    def initiate_device_flow(self):
        """Initie le flux d'authentification par code d'appareil"""
        flow = self.app.initiate_device_flow(scopes=CONFIG['SCOPES'])
        if "user_code" not in flow:
            raise Exception("Échec initialisation device flow")
        return flow
    
    def acquire_token_by_device_flow(self, flow):
        """Complète l'authentification par code d'appareil"""
        result = self.app.acquire_token_by_device_flow(flow)
        if "access_token" in result:
            self._save_cache()
            return result["access_token"]
        raise Exception(f"Authentification échouée: {result}")
    
    def _auth_headers(self):
        """Headers d'authentification pour les requêtes API"""
        token = self.get_token()
        if not token:
            raise Exception("Token d'authentification manquant")
        return {"Authorization": f"Bearer {token}"}
    
    def make_graph_request(self, method, url, **kwargs):
        """Effectue une requête vers Microsoft Graph"""
        try:
            headers = self._auth_headers()
            if 'headers' in kwargs:
                headers.update(kwargs['headers'])
            kwargs['headers'] = headers
            
            response = requests.request(method, url, **kwargs)
            logger.info(f"{method} {url} - Status: {response.status_code}")
            
            if response.status_code == 401:
                raise Exception("Token expiré - réauthentification nécessaire")
            
            response.raise_for_status()
            return response.json() if response.text else None
            
        except Exception as e:
            logger.error(f"Erreur requête Graph: {e}")
            raise
    
    def get_notebooks(self):
        """Récupère la liste des carnets"""
        url = f"{CONFIG['GRAPH_URL']}/notebooks"
        data = self.make_graph_request('GET', url)
        return data.get('value', [])
    
    def get_sections(self, notebook_id):
        """Récupère les sections d'un carnet"""
        url = f"{CONFIG['GRAPH_URL']}/notebooks/{notebook_id}/sections"
        data = self.make_graph_request('GET', url)
        return data.get('value', [])
    
    def get_pages(self, section_id):
        """Récupère les pages d'une section"""
        url = f"{CONFIG['GRAPH_URL']}/sections/{section_id}/pages"
        data = self.make_graph_request('GET', url)
        return data.get('value', [])
    
    def get_page_content(self, page_id):
        """Récupère le contenu HTML d'une page"""
        url = f"{CONFIG['GRAPH_URL']}/pages/{page_id}/content"
        try:
            headers = self._auth_headers()
            response = requests.get(url, headers=headers)
            response.raise_for_status()
            return response.text
        except Exception as e:
            logger.error(f"Erreur récupération contenu page: {e}")
            raise
    
    def create_page(self, section_id, title, content_html):
        """Crée une nouvelle page"""
        url = f"{CONFIG['GRAPH_URL']}/sections/{section_id}/pages"
        
        html_document = f"""<!DOCTYPE html>
<html>
<head>
    <title>{title}</title>
    <meta name="created" content="{datetime.now().isoformat()}" />
</head>
<body>
    {content_html}
</body>
</html>"""
        
        try:
            headers = self._auth_headers()
            headers['Content-Type'] = 'text/html'
            
            response = requests.post(url, headers=headers, data=html_document.encode('utf-8'))
            response.raise_for_status()
            return response.json()
            
        except Exception as e:
            logger.error(f"Erreur création page: {e}")
            raise
    
    def get_page_metadata(self, page_id):
        """Récupère les métadonnées d'une page"""
        url = f"{CONFIG['GRAPH_URL']}/pages/{page_id}"
        return self.make_graph_request('GET', url)
    
    def update_page_content(self, page_id, operations):
        """Met à jour le contenu d'une page via PATCH"""
        url = f"{CONFIG['GRAPH_URL']}/pages/{page_id}/content"
        
        try:
            # Récupération de l'ETag
            metadata = self.get_page_metadata(page_id)
            etag = metadata.get('eTag') or metadata.get('@odata.etag')
            
            headers = self._auth_headers()
            headers['Content-Type'] = 'application/json'
            if etag:
                headers['If-Match'] = etag
            
            response = requests.patch(url, headers=headers, data=json.dumps(operations))
            response.raise_for_status()
            return True
            
        except Exception as e:
            logger.error(f"Erreur mise à jour page: {e}")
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
                return jsonify({'error': 'Authentification requise', 'code': 'AUTH_REQUIRED'}), 401
            return f(*args, **kwargs)
        except Exception as e:
            return jsonify({'error': str(e), 'code': 'AUTH_ERROR'}), 401
    return decorated_function

# Routes de l'application

@app.route('/')
def index():
    """Page principale de l'application"""
    return send_from_directory('.', 'index.html')

@app.route('/<path:filename>')
def serve_static(filename):
    """Sert les fichiers statiques"""
    return send_from_directory('.', filename)

@app.route('/api/auth/device-flow', methods=['POST'])
def initiate_auth():
    """Initie le flux d'authentification"""
    try:
        flow = onenote_api.initiate_device_flow()
        return jsonify({
            'verification_uri': flow['verification_uri'],
            'user_code': flow['user_code'],
            'message': flow['message'],
            'device_code': flow['device_code']
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/auth/token', methods=['POST'])
def acquire_token():
    """Complète l'authentification"""
    try:
        data = request.json
        flow = data.get('flow')
        
        token = onenote_api.acquire_token_by_device_flow(flow)
        return jsonify({'success': True, 'token': token[:20] + '...'})
    except Exception as e:
        return jsonify({'error': str(e)}), 400

@app.route('/api/auth/status')
def auth_status():
    """Vérifie le statut d'authentification"""
    try:
        token = onenote_api.get_token()
        return jsonify({'authenticated': bool(token)})
    except Exception as e:
        return jsonify({'authenticated': False, 'error': str(e)})

@app.route('/api/notebooks')
@require_auth
def get_notebooks():
    """Récupère la liste des carnets"""
    try:
        notebooks = onenote_api.get_notebooks()
        return jsonify(notebooks)
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/notebooks/<notebook_id>/sections')
@require_auth
def get_sections(notebook_id):
    """Récupère les sections d'un carnet"""
    try:
        sections = onenote_api.get_sections(notebook_id)
        return jsonify(sections)
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/sections/<section_id>/pages')
@require_auth
def get_pages(section_id):
    """Récupère les pages d'une section"""
    try:
        pages = onenote_api.get_pages(section_id)
        return jsonify(pages)
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/pages/<page_id>/content')
@require_auth
def get_page_content(page_id):
    """Récupère le contenu d'une page"""
    try:
        content = onenote_api.get_page_content(page_id)
        return jsonify({'content': content})
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/sections/<section_id>/pages', methods=['POST'])
@require_auth
def create_page(section_id):
    """Crée une nouvelle page"""
    try:
        data = request.json
        title = data.get('title', 'Nouvelle page')
        content = data.get('content', '<p>Contenu de la page...</p>')
        
        result = onenote_api.create_page(section_id, title, content)
        return jsonify(result)
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/pages/<page_id>/content', methods=['PATCH'])
@require_auth
def update_page(page_id):
    """Met à jour le contenu d'une page"""
    try:
        operations = request.json
        result = onenote_api.update_page_content(page_id, operations)
        return jsonify({'success': result})
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/health')
def health():
    """Point de santé de l'API"""
    return jsonify({
        'status': 'healthy',
        'timestamp': datetime.now().isoformat(),
        'version': '1.0.0'
    })

if __name__ == '__main__':
    print("🚀 Démarrage de OneNote Explorer")
    print("📱 Application disponible sur: http://localhost:5000")
    print("🔑 Authentifiez-vous pour commencer")
    
    app.run(debug=True, host='0.0.0.0', port=5000)