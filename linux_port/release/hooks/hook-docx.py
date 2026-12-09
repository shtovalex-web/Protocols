# -*- coding: utf-8 -*-
"""PyInstaller: всегда включать templates python-docx (default-header.xml и др.)."""

from PyInstaller.utils.hooks import collect_data_files, collect_submodules

datas = collect_data_files("docx")
hiddenimports = collect_submodules("docx")
