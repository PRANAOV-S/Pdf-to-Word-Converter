# PDF to Word Converter Environment Setup
# ======================================
# This file documents Python version requirements

# Python Version Requirements
# -------------------
# - Minimum: Python 3.9
# - Recommended: Python 3.10+ (for LiteParse support)

# Installation Options
# ================

## Option 1: Python 3.10+ (Recommended)
# --------------------------------
# Install Python 3.10 via Homebrew:
brew install python@3.10

# Create virtual environment:
python3.10 -m venv .venv

# Activate and install:
source .venv/bin/activate
pip install -r requirements.txt

# Install LiteParse (requires Python 3.10+):
pip install liteparse


## Option 2: Python 3.9 (Limited)
# -----------------------------
# Works for all features except LiteParse
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt


## Option 3: Container (Recommended for production)
# -----------------------------------------
# Use the included Dockerfile (when available)

# Quick Start with .venv_310
# ======================
# A Python 3.10 virtual environment is already set up:
# 
# cd PDF CONVERTER
# source .venv_310/bin/activate
# python app.py


## Runtime Note
# ===========
# LiteParse requires:
# - Python 3.10+
# - Node.js >= 18