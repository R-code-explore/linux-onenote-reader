#!/bin/bash
# OneNote Explorer - Script de démarrage Linux/Mac
# Rendez ce fichier exécutable: chmod +x lancer.sh
# Puis lancez: ./lancer.sh

# Couleurs pour l'affichage
RED='\033[0;31m'
GREEN='\033[0;32m'
BLUE='\033[0;34m'
YELLOW='\033[1;33m'
NC='\033[0m' # No Color

echo -e "${BLUE}========================================${NC}"
echo -e "${BLUE}  OneNote Explorer - Lancement Unix${NC}"
echo -e "${BLUE}========================================${NC}"
echo

# Vérification Python
if ! command -v python3 &> /dev/null; then
    if ! command -v python &> /dev/null; then
        echo -e "${RED}❌ Python n'est pas installé ou non trouvé dans PATH${NC}"
        echo
        echo "Installez Python depuis: https://python.org/downloads"
        echo "Ou via votre gestionnaire de paquets:"
        echo "  Ubuntu/Debian: sudo apt install python3"
        echo "  macOS: brew install python3"
        echo "  CentOS/RHEL: sudo yum install python3"
        exit 1
    else
        PYTHON_CMD="python"
    fi
else
    PYTHON_CMD="python3"
fi

echo -e "${GREEN}✅ Python détecté${NC}"
$PYTHON_CMD --version
echo

# Vérification des fichiers
if [ ! -f "start.py" ]; then
    echo -e "${RED}❌ Fichier start.py manquant${NC}"
    echo "Assurez-vous d'être dans le bon dossier"
    exit 1
fi

echo -e "${YELLOW}📦 Lancement de l'application...${NC}"
echo

# Lancement
$PYTHON_CMD start.py

echo
echo -e "${GREEN}Application fermée.${NC}"