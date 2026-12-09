# -*- coding: utf-8 -*-
"""Адаптеры к доменной логике без tkinter/Qt в ядре.

Сюда постепенно переносить вызовы employees_io, protocol_docx, protocol_journal и т.д.
"""

from .employees_service import ArchiveMoveResult, EmployeesService
from .forms_catalog import FormsCatalog, FormsCatalogError, default_forms_dir
from .journal_service import JournalService
from .mintrud_service import MintrudExportResult, MintrudService, MintrudServiceError
from .protocol_build_service import (
    ProtocolBuildRequest,
    ProtocolBuildResult,
    ProtocolBuildService,
)
from .protocol_odt import ProtocolOdtError, ProtocolOdtResult, fill_protocol_odt
from .settings_service import SettingsService
from .trained_registry_service import TrainedRegistryService, format_grade_with_registry

__all__ = [
    "ArchiveMoveResult",
    "EmployeesService",
    "FormsCatalog",
    "FormsCatalogError",
    "JournalService",
    "MintrudExportResult",
    "MintrudService",
    "MintrudServiceError",
    "ProtocolBuildRequest",
    "ProtocolBuildResult",
    "ProtocolBuildService",
    "ProtocolOdtError",
    "ProtocolOdtResult",
    "SettingsService",
    "TrainedRegistryService",
    "default_forms_dir",
    "fill_protocol_odt",
    "format_grade_with_registry",
]
