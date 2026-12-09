"""kami-excel: diagnose, fix and score Japanese '神エクセル' spreadsheets for machine readability."""
from .checks import Diagnosis, Issue, diagnose
from .fixer import FixResult, fix
from .merge import merge_files
from .rules import RULES
from .scoring import Score, score

__all__ = ["diagnose", "fix", "merge_files", "score", "Diagnosis", "Issue", "FixResult", "Score", "RULES"]
__version__ = "0.2.0"
