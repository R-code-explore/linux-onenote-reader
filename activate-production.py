#!/usr/bin/env python3
"""
OneNote Explorer - Activation Mode Production
Script pour basculer vers la vraie authentification Microsoft
"""

import os
import shutil
import sys
from pathlib import Path

def backup_files():
    """Sauvegarde les fichiers originaux"""
    files_to_backup = [
        ('server.py', 'server-dev.py.bak'),
        ('app.js', 'app-dev.js.bak')
    ]
    
    print("📦 Sauvegarde des fichiers de développement...")
    
    for original, backup in files_to_backup:
        if os.path.exists(original):
            shutil.copy2(original, backup)
            print(f"✅ {original} → {backup}")
        else:
            print(f"⚠️ {original} non trouvé")

def activate_production():
    """Active les fichiers de production"""
    files_to_replace = [
        ('server-production.py', 'server.py'),
        ('app-production.js', 'app.js')
    ]
    
    print("\n🚀 Activation du mode production...")
    
    for source, target in files_to_replace:
        if os.path.exists(source):
            shutil.copy2(source, target)
            print(f"✅ {source} → {target}")
        else:
            print(f"❌ {source} manquant - créez-le d'abord")
            return False
    
    return True

def verify_production_files():
    """Vérifie que les fichiers de production sont corrects"""
    required_files = [
        'server.py',
        'app.js',
        'index.html',
        'style.css'
    ]
    
    print("\n🔍 Vérification des fichiers...")
    
    missing = []
    for file in required_files:
        if os.path.exists(file):
            print(f"✅ {file}")
        else:
            print(f"❌ {file} manquant")
            missing.append(file)
    
    return len(missing) == 0

def check_production_config():
    """Vérifie la configuration de production"""
    checks = []
    
    # Vérifier server.py
    if os.path.exists('server.py'):
        with open('server.py', 'r', encoding='utf-8') as f:
            content = f.read()
            if 'MODE PRODUCTION' in content and 'ENABLE_MOCK_MODE = False' in content:
                checks.append("✅ Serveur configuré en production")
            else:
                checks.append("❌ Serveur pas en mode production")
    
    # Vérifier app.js
    if os.path.exists('app.js'):
        with open('app.js', 'r', encoding='utf-8') as f:
            content = f.read()
            if 'USE_MOCK_DATA = false' in content:
                checks.append("✅ Frontend configuré en production")
            else:
                checks.append("❌ Frontend pas en mode production")
    
    print("\n⚙️ Configuration:")
    for check in checks:
        print(f"  {check}")
    
    return all("✅" in check for check in checks)

def clean_cache():
    """Nettoie le cache de développement"""
    cache_files = [
        'token_cache.json',
        'token_cache.bin',
        '__pycache__',
        '.pytest_cache'
    ]
    
    print("\n🧹 Nettoyage du cache...")
    
    for cache_file in cache_files:
        if os.path.exists(cache_file):
            if os.path.isdir(cache_file):
                shutil.rmtree(cache_file)
            else:
                os.remove(cache_file)
            print(f"🗑️ {cache_file} supprimé")

def display_instructions():
    """Affiche les instructions post-activation"""
    print("\n" + "="*60)
    print("🎉 MODE PRODUCTION ACTIVÉ !")
    print("="*60)
    print("📋 Prochaines étapes:")
    print()
    print("1. 🚀 Lancez le serveur:")
    print("   python server.py")
    print("   ou")
    print("   python start.py")
    print()
    print("2. 🌐 Ouvrez votre navigateur:")
    print("   http://localhost:5000")
    print()
    print("3. 🔑 Authentification Microsoft:")
    print("   • Cliquez 'Se connecter'")
    print("   • Suivez les étapes Microsoft")
    print("   • Code d'appareil requis")
    print()
    print("4. 📓 Explorez vos vrais carnets OneNote !")
    print()
    print("⚠️  IMPORTANT:")
    print("• Fini la simulation - vraie API Microsoft")
    print("• Connexion Internet requise")
    print("• Compte Microsoft avec OneNote nécessaire")
    print()
    print("🔧 En cas de problème:")
    print("• Vérifiez /api/health pour le statut")
    print("• Consultez les logs dans le terminal")
    print("• Supprimez token_cache.json si erreur auth")
    print("="*60)

def main():
    """Fonction principale"""
    print("🔄 OneNote Explorer - Activation Production")
    print("="*50)
    
    # Vérifier le répertoire courant
    if not os.path.exists('start.py'):
        print("❌ Exécutez ce script depuis le dossier de l'application")
        sys.exit(1)
    
    # Étapes d'activation
    try:
        # 1. Sauvegarde
        backup_files()
        
        # 2. Activation
        if not activate_production():
            print("❌ Échec activation - fichiers manquants")
            sys.exit(1)
        
        # 3. Vérification
        if not verify_production_files():
            print("❌ Fichiers manquants après activation")
            sys.exit(1)
        
        # 4. Configuration
        if not check_production_config():
            print("⚠️ Configuration peut-être incorrecte")
        
        # 5. Nettoyage
        clean_cache()
        
        # 6. Instructions
        display_instructions()
        
        return True
        
    except Exception as e:
        print(f"❌ Erreur durant l'activation: {e}")
        return False

if __name__ == "__main__":
    success = main()
    if success:
        print("\n✨ Activation terminée - prêt pour production !")
    else:
        print("\n💥 Activation échouée")
        sys.exit(1)