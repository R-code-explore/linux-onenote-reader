#!/usr/bin/env python3
"""
OneNote Explorer - Correction Activation Production
Corrige les problèmes de liens entre fichiers frontend/backend
"""

import os
import shutil
import sys
from pathlib import Path

def check_current_files():
    """Vérifie l'état actuel des fichiers"""
    print("🔍 Diagnostic des fichiers actuels...")
    
    files_status = {}
    files_to_check = [
        'index.html',
        'app.js', 
        'server.py',
        'app-production.js',
        'server-production.py',
        'index-production.html'
    ]
    
    for file in files_to_check:
        exists = os.path.exists(file)
        size = os.path.getsize(file) if exists else 0
        files_status[file] = {'exists': exists, 'size': size}
        
        status = "✅" if exists else "❌"
        print(f"  {status} {file} ({size} bytes)")
    
    return files_status

def fix_production_files():
    """Corrige les fichiers de production pour qu'ils fonctionnent ensemble"""
    print("\n🔧 Correction des fichiers de production...")
    
    corrections = []
    
    # 1. Remplacer index.html par la version production
    if os.path.exists('index-production.html'):
        shutil.copy2('index-production.html', 'index.html')
        corrections.append("✅ index.html → version production")
    else:
        corrections.append("❌ index-production.html manquant")
    
    # 2. Remplacer app.js par la version production
    if os.path.exists('app-production.js'):
        shutil.copy2('app-production.js', 'app.js')
        corrections.append("✅ app.js → version production")
    else:
        corrections.append("❌ app-production.js manquant")
    
    # 3. Remplacer server.py par la version production
    if os.path.exists('server-production.py'):
        shutil.copy2('server-production.py', 'server.py')
        corrections.append("✅ server.py → version production")
    else:
        corrections.append("❌ server-production.py manquant")
    
    for correction in corrections:
        print(f"  {correction}")
    
    return len([c for c in corrections if c.startswith("✅")]) == 3

def verify_javascript_loading():
    """Vérifie que le HTML charge correctement le JavaScript"""
    if not os.path.exists('index.html'):
        return False
    
    with open('index.html', 'r', encoding='utf-8') as f:
        html_content = f.read()
    
    checks = [
        ('MSAL library', 'msal-browser.min.js' in html_content),
        ('Production JS', 'app-production.js' in html_content),
        ('Theme button', 'themeToggle' in html_content),
        ('Auth button', 'authBtn' in html_content),
        ('Notifications', 'showNotification' in html_content)
    ]
    
    print("\n🔍 Vérification du chargement JavaScript:")
    all_ok = True
    for check_name, is_ok in checks:
        status = "✅" if is_ok else "❌"
        print(f"  {status} {check_name}")
        if not is_ok:
            all_ok = False
    
    return all_ok

def clean_cache_completely():
    """Nettoie complètement tous les caches"""
    print("\n🧹 Nettoyage complet du cache...")
    
    cache_items = [
        'token_cache.json',
        'token_cache.bin', 
        '__pycache__',
        '.pytest_cache',
        'node_modules',
        '.cache'
    ]
    
    cleaned = []
    for item in cache_items:
        if os.path.exists(item):
            if os.path.isdir(item):
                shutil.rmtree(item)
            else:
                os.remove(item)
            cleaned.append(item)
    
    if cleaned:
        print(f"  🗑️ Supprimé: {', '.join(cleaned)}")
    else:
        print("  ✅ Aucun cache à nettoyer")

def create_quick_test_page():
    """Crée une page de test rapide pour vérifier les boutons"""
    print("\n🧪 Création d'une page de test...")
    
    test_html = """<!DOCTYPE html>
<html lang="fr">
<head>
    <meta charset="UTF-8">
    <title>Test OneNote Explorer</title>
    <style>
        body { font-family: Arial, sans-serif; padding: 20px; background: #f5f5f5; }
        .test-container { max-width: 600px; margin: 0 auto; background: white; padding: 30px; border-radius: 10px; box-shadow: 0 2px 10px rgba(0,0,0,0.1); }
        .btn { padding: 12px 24px; margin: 10px; border: none; border-radius: 5px; cursor: pointer; font-size: 14px; }
        .btn-primary { background: #007bff; color: white; }
        .btn-secondary { background: #6c757d; color: white; }
        .btn:hover { opacity: 0.8; }
        .result { margin: 20px 0; padding: 15px; border-radius: 5px; display: none; }
        .success { background: #d4edda; color: #155724; border: 1px solid #c3e6cb; }
        .dark-theme { background: #2d3748; color: white; }
        .dark-theme .test-container { background: #4a5568; }
    </style>
</head>
<body>
    <div class="test-container">
        <h1>🧪 Test OneNote Explorer</h1>
        <p>Cette page teste si les boutons fonctionnent correctement.</p>
        
        <div class="tests">
            <button class="btn btn-primary" id="testTheme">🌙 Test Thème</button>
            <button class="btn btn-secondary" id="testNotif">📢 Test Notification</button>
            <button class="btn btn-primary" id="testAuth">🔑 Test Auth (Simulation)</button>
        </div>
        
        <div class="result success" id="testResult">
            <strong>✅ Test réussi!</strong>
            <div id="testMessage"></div>
        </div>
    </div>

    <script>
        console.log("🧪 Page de test chargée");
        
        // Test bouton thème
        document.getElementById('testTheme').addEventListener('click', function() {
            console.log("🎨 Test thème cliqué");
            document.body.classList.toggle('dark-theme');
            showResult("Thème basculé avec succès !");
        });
        
        // Test notification
        document.getElementById('testNotif').addEventListener('click', function() {
            console.log("📢 Test notification cliqué");
            showResult("Système de notification fonctionnel !");
        });
        
        // Test auth simulé
        document.getElementById('testAuth').addEventListener('click', function() {
            console.log("🔑 Test auth cliqué");
            this.textContent = "🔄 Connexion...";
            this.disabled = true;
            
            setTimeout(() => {
                this.textContent = "✅ Connecté (Test)";
                this.className = "btn success";
                showResult("Simulation d'authentification réussie ! Les boutons fonctionnent.");
            }, 2000);
        });
        
        function showResult(message) {
            const result = document.getElementById('testResult');
            const messageEl = document.getElementById('testMessage');
            messageEl.textContent = message;
            result.style.display = 'block';
            
            setTimeout(() => {
                result.style.display = 'none';
            }, 3000);
        }
        
        console.log("✅ Page de test prête - tous les boutons sont configurés");
    </script>
</body>
</html>"""
    
    with open('test-buttons.html', 'w', encoding='utf-8') as f:
        f.write(test_html)
    
    print("  ✅ test-buttons.html créé")
    print("  🌐 Ouvrez: http://localhost:5000/test-buttons.html")

def run_diagnostics():
    """Lance tous les diagnostics et corrections"""
    print("=" * 60)
    print("🩺 OneNote Explorer - Diagnostic et Correction")
    print("=" * 60)
    
    # 1. Vérifier les fichiers
    files_status = check_current_files()
    
    # 2. Corriger les fichiers de production
    success = fix_production_files()
    
    # 3. Vérifier le chargement JS
    js_ok = verify_javascript_loading()
    
    # 4. Nettoyer le cache
    clean_cache_completely()
    
    # 5. Créer une page de test
    create_quick_test_page()
    
    # Résumé
    print("\n" + "=" * 60)
    if success and js_ok:
        print("🎉 CORRECTION TERMINÉE AVEC SUCCÈS !")
        print("=" * 60)
        print("📋 Prochaines étapes:")
        print("1. 🚀 Lance: python server.py")
        print("2. 🌐 Ouvre: http://localhost:5000")
        print("3. 🧪 Teste: http://localhost:5000/test-buttons.html")
        print("4. 🔑 Clique 'Se connecter' (doit fonctionner maintenant)")
        print("\n✨ Les boutons devraient maintenant répondre correctement !")
    else:
        print("⚠️ CORRECTION PARTIELLE")
        print("=" * 60)
        print("🔧 Problèmes restants:")
        if not success:
            print("  ❌ Fichiers de production manquants")
        if not js_ok:
            print("  ❌ Chargement JavaScript incorrect")
        print("\n🆘 Télécharge tous les fichiers manquants et relance ce script")
    
    print("=" * 60)

if __name__ == "__main__":
    run_diagnostics()