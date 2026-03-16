#!/bin/bash
# ============================================
# AutoDocumente - Launcher macOS/Linux (dev mode)
# ============================================
# Instaleaza dependentele si porneste aplicatia.
# Browserul se deschide automat.

echo "Instalez dependentele..."
pip3 install -r requirements.txt > /dev/null 2>&1

echo "Pornesc AutoDocumente..."
python3 app.py
