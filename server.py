"""
OneNote Explorer - Serveur Flask FINAL
Version corrigée et simplifiée
"""

from flask import Flask, send_from_directory, jsonify
from flask_cors import CORS
import os
import logging

# Configuration logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

app = Flask(__name__, static_folder='.', template_folder='.')
CORS(app, origins=["http://localhost:5000", "http://127.0.0.1:5000"])

@app.route('/')
def index():
    """Page principale"""
    logger.info("📱 Serving index.html")
    return send_from_directory('.', 'index.html')

@app.route('/<path:filename>')
def serve_static(filename):
    """Sert tous les fichiers statiques"""
    logger.info(f"📦 Serving: {filename}")
    if os.path.exists(filename):
        return send_from_directory('.', filename)
    else:
        logger.warning(f"❌ File not found: {filename}")
        return "File not found", 404

@app.route('/api/health')
def health():
    """Point de santé"""
    return jsonify({
        'status': 'healthy',
        'mode': 'production',
        'version': '3.0.0',
        'message': 'Serveur fonctionnel - Auth côté client'
    })

# Gestion des erreurs
@app.errorhandler(404)
def not_found(error):
    return jsonify({'error': 'Ressource non trouvée'}), 404

@app.errorhandler(500)
def internal_error(error):
    logger.error(f"❌ Erreur serveur: {error}")
    return jsonify({'error': 'Erreur interne du serveur'}), 500

if __name__ == '__main__':
    print("=" * 60)
    print("🚀 OneNote Explorer - SERVEUR SIMPLIFIÉ v3.0")
    print("=" * 60)
    print("📱 Application: http://localhost:5000")
    print("🔑 Authentification: Côté client (MSAL Browser)")
    print("📊 Health check: http://localhost:5000/api/health")
    print("=" * 60)
    print("✨ Serveur simplifié - Toute la logique auth est côté client")
    print("📋 Étapes:")
    print("1. Ouvrez http://localhost:5000")
    print("2. Cliquez 'Se connecter' (popup Microsoft)")
    print("3. Explorez vos carnets OneNote !")
    print("=" * 60)
    
    app.run(debug=False, host='0.0.0.0', port=5000)