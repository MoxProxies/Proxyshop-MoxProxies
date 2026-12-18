"""
* Load Global Application State
"""
# Standard Library Imports
from contextlib import suppress
import sys

# Third Party Imports
from dynaconf import Validator
from omnitils.files import get_project_version

# Local Imports
from .console import TerminalConsole
from ._config import AppConfig
from ._loader import get_all_plugins, get_all_templates, get_template_map, get_template_map_defaults
from ._state import AppConstants, AppEnvironment, PATH
from src.utils.adobe import PhotoshopHandler

"""
* Globally Loaded Objects
"""


def get_app_version() -> str:
    """Returns the app's version string.

    Notes:
        Read from the project file, which a release build copies beside the executable.
        A build which failed to copy it should report an unknown version rather than
        refuse to start, which is what a missing file did before:

            Failed to execute script 'main' due to unhandled exception:
            Data file does not exist: ...\\dist\\pyproject.toml

    Returns:
        Version string, or '0.0.0' if the project file can't be read.
    """
    with suppress(Exception):
        return get_project_version(PATH.PROJECT_FILE)
    return '0.0.0'


# Global environment object (dynaconf)
ENV = AppEnvironment(
    envvar_prefix='PROXYSHOP',
    settings_files=[PATH.SRC_DATA_ENV, PATH.SRC_DATA_ENV_DEFAULT],
    validators=[
        Validator('API_GOOGLE', cast=str, default=''),
        Validator('API_AMAZON', cast=str, default=''),
        Validator('PS_ERROR_DIALOG', cast=bool, default=False),
        Validator('PS_VERSION', cast=AppEnvironment.string_or_none, default=None),
        Validator('HEADLESS', cast=bool, default=False),
        Validator('DEV_MODE', cast=bool, default=bool(not hasattr(sys, '_MEIPASS'))),
        Validator('TEST_MODE', cast=bool, default=False),
        Validator('VERSION', cast=str, default=get_app_version()),
        Validator('FORCE_RELOAD', cast=bool, default=False)
    ],
    apply_default_on_none=True
)

# Global constants object
CON = AppConstants()

# Global settings object
CFG = AppConfig(env=ENV)

# Global Photoshop handler
APP = PhotoshopHandler(env=ENV)

# Conditionally import the GUI console
if not ENV.HEADLESS:
    from src.gui.console import GUIConsole as Console
else:
    Console = TerminalConsole
CONSOLE = Console(cfg=CFG, env=ENV)

# Global plugins and templates
PLUGINS = get_all_plugins(con=CON, env=ENV)
TEMPLATES = get_all_templates(con=CON, env=ENV, plugins=PLUGINS)
TEMPLATE_MAP = get_template_map(templates=TEMPLATES)
TEMPLATE_DEFAULTS = get_template_map_defaults(TEMPLATE_MAP)

# Export objects
__all__ = ['APP', 'CFG', 'CON', 'CONSOLE', 'ENV', 'PATH']
