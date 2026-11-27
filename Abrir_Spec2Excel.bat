@echo off
REM Abre a janela do Spec2Excel (duplo clique neste arquivo)
cd /d "%~dp0"
start "" pythonw -m spec2excel
