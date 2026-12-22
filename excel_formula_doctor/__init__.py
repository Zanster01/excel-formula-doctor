"""ExcelFormulaDoctor — broken Excel formula, Hinglish mein ilaaj."""
from .doctor import Diagnosis, Issue, diagnose, format_diagnosis

__version__ = "0.1.0"
__all__ = ["Diagnosis", "Issue", "diagnose", "format_diagnosis", "__version__"]
