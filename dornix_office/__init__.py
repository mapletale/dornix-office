"""Dornix Office: a complete office suite for the terminal, built on Dornix Editor (ded)."""

import warnings

__version__ = "0.2.1"

# cryptography says on every start that Python 3.8 is old; a program on a terminal has no place for that
warnings.filterwarnings("ignore", message="Python 3.8 is no longer supported")
