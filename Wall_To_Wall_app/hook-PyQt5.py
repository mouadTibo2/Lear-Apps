### hook-PyQt5.py
from PyInstaller.utils.hooks import collect_submodules, collect_data_files

# Inclure tous les sous-modules Qt
hiddenimports = collect_submodules('PyQt5')

# Inclure tous les fichiers de données utiles
datas = collect_data_files('PyQt5')
