#!/usr/bin/env python3
"""
OneNote Explorer - Script de démarrage
Lance l'application OneNote Explorer avec configuration automatique
"""

import os
import sys
import webbrowser
import time
import subprocess
from pathlib import Path

def check_python_version():
    """Vérifie que Python 3.8+ est installé"""
    if sys.version_info < (3, 8):
        print("❌ Python 3.8 ou supérieur requis")
        print(f"Version actuelle: {sys.version}")
        sys.exit(1)
    print(f"✅ Python {sys.version.split()[0]} détecté")

def check_requirements():
    """Vérifie et installe les dépendances"""
    requirements_file = Path(__file__).parent / "requirements.txt"
    
    if not requirements_file.exists():
        print("❌ Fichier requirements.txt manquant")
        sys.exit(1)
    
    print("📦 Vérification des dépendances...")
    try:
        # Tenter d'importer les modules principaux
        import flask
        import msal
        import requests
        print("✅ Dépendances déjà installées")
    except ImportError:
        print("📥 Installation des dépendances...")
        try:
            subprocess.check_call([
                sys.executable, "-m", "pip", "install", "-r", str(requirements_file)
            ])
            print("✅ Dépendances installées avec succès")
        except subprocess.CalledProcessError:
            print("❌ Erreur lors de l'installation des dépendances")
            print("Essayez manuellement: pip install -r requirements.txt")
            sys.exit(1)

def check_files():
    """Vérifie que tous les fichiers nécessaires sont présents"""
    required_files = [
        "server.py",
        "index.html", 
        "style.css",
        "app.js"
    ]
    
    current_dir = Path(__file__).parent
    missing_files = []
    
    for file in required_files:
        if not (current_dir / file).exists():
            missing_files.append(file)
    
    if missing_files:
        print(f"❌ Fichiers manquants: {', '.join(missing_files)}")
        print("Assurez-vous d'avoir tous les fichiers de l'application")
        sys.exit(1)
    
    print("✅ Tous les fichiers requis sont présents")

def start_server():
    """Démarre le serveur Flask"""
    print("\n🚀 Démarrage de OneNote Explorer...")
    print("📱 Application disponible sur: http://localhost:5000")
    print("🔑 Une page va s'ouvrir pour l'authentification")
    print("\n📋 Instructions:")
    print("1. Cliquez sur 'Se connecter' dans l'application")
    print("2. Suivez les instructions d'authentification Microsoft")
    print("3. Explorez vos carnets OneNote !")
    print("\n🛑 Pour arrêter: Ctrl+C dans ce terminal")
    print("=" * 60)
    
    # Ouvrir le navigateur après un délai
    def open_browser():
        time.sleep(2)
        webbrowser.open("http://localhost:5000")
    
    import threading
    browser_thread = threading.Thread(target=open_browser)
    browser_thread.daemon = True
    browser_thread.start()
    
    # Démarrer le serveur
    try:
        from server import app
        app.run(debug=False, host='0.0.0.0', port=5000)
    except KeyboardInterrupt:
        print("\n\n🛑 Arrêt de l'application")
        print("Merci d'avoir utilisé OneNote Explorer !")
    except Exception as e:
        print(f"❌ Erreur lors du démarrage: {e}")
        sys.exit(1)

def main():
    """Fonction principale"""
    print("=" * 60)
    print("🗒️  OneNote Explorer - Démarrage automatique")
    print("=" * 60)
    
    # Vérifications préalables
    check_python_version()
    check_requirements()
    check_files()
    
    # Démarrage de l'application
    start_server()

if __name__ == "__main__":
    main()