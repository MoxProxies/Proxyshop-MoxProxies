"""
* Tests: App Version

The app reads its version out of `pyproject.toml` at import time. A release build runs
from a `dist` folder beside the executable, so the file has to be copied there, and it
wasn't: the built app died before its window appeared.

    Failed to execute script 'main' due to unhandled exception:
    Data file does not exist: ...\\dist\\pyproject.toml

Two things are checked. The release manifest must ship the file, and reading it must
degrade to an unknown version rather than take the app down, so a packaging slip costs
a version string instead of the whole release.
"""
# Standard Library
import ast
from pathlib import Path
import sys
import types
from typing import Any

# Third Party
import re
import yaml

REPO = Path(__file__).parents[1]
INIT = REPO / 'src' / '__init__.py'
DIST = REPO / 'src' / 'data' / 'build' / 'dist.yml'
PROJECT = REPO / 'pyproject.toml'
CHANGELOG = REPO / 'CHANGELOG.md'
GUI = REPO / 'src' / 'gui' / 'app.py'

# This fork's repository, which the update check must ask about
REPOSITORY = 'MoxProxies/Proxyshop-MoxProxies'


def load_get_app_version(reader: Any) -> Any:
    """Loads the version helper against a stubbed project file reader.

    Notes:
        `src` imports the whole Windows-only Photoshop stack, so the function is
        compiled on its own from the module's source.

    Args:
        reader: Stands in for `omnitils.files.get_project_version`.

    Returns:
        The `get_app_version` implementation.
    """
    tree = ast.parse(INIT.read_text(encoding='utf-8'), filename=str(INIT))
    found = [n for n in tree.body
             if isinstance(n, ast.FunctionDef) and n.name == 'get_app_version']
    assert found, 'get_app_version is no longer defined in src/__init__.py'

    module = types.ModuleType('app_version')
    module.__dict__.update({
        'suppress': __import__('contextlib').suppress,
        'get_project_version': reader,
        'PATH': types.SimpleNamespace(PROJECT_FILE=PROJECT)})
    sys.modules['app_version'] = module
    exec(compile(ast.Module(body=found, type_ignores=[]), str(INIT), 'exec'), module.__dict__)
    return module.get_app_version


def test_the_release_ships_the_file_the_app_reads():
    """`pyproject.toml` must be copied into a release build.

    Notes:
        Without it the built executable raises before the window appears, because the
        version is resolved while `src` is still being imported.
    """
    config = yaml.safe_load(DIST.read_text(encoding='utf-8'))
    files = [Path(*parts).as_posix() for parts in config['copy']['base']['files']]
    assert 'pyproject.toml' in files, (
        f'A release build copies {files}, which leaves out the project file the app '
        f'reads its version from at startup.')


def test_a_missing_project_file_does_not_stop_the_app():
    """An unreadable project file must cost the version string, not the app."""
    def raises(_path):
        raise FileNotFoundError('Data file does not exist')

    assert load_get_app_version(raises)() == '0.0.0'


def test_the_version_is_read_when_the_file_is_there():
    """The real version must still be reported when the file can be read."""
    assert load_get_app_version(lambda _path: '1.13.2')() == '1.13.2'


def test_the_version_helper_is_defined_before_it_is_used():
    """The helper must appear above the code which calls it.

    Notes:
        Everything here runs while the module is being imported, so a definition
        placed below its caller raises NameError on startup. Compiling the file does
        not catch it.
    """
    tree = ast.parse(INIT.read_text(encoding='utf-8'), filename=str(INIT))
    defined = next(
        (n.lineno for n in tree.body
         if isinstance(n, ast.FunctionDef) and n.name == 'get_app_version'), None)
    assert defined, 'get_app_version is no longer defined in src/__init__.py'

    used = [n.lineno for n in ast.walk(tree)
            if isinstance(n, ast.Call) and isinstance(n.func, ast.Name)
            and n.func.id == 'get_app_version']
    assert used, 'get_app_version is never called, so the version is no longer read'
    assert defined < min(used), (
        f'get_app_version is defined on line {defined} but called on line {min(used)}, '
        f'which raises NameError while the module is being imported.')


def get_declared_versions() -> list[str]:
    """Collects every version declared in the project file.

    Notes:
        Parsed rather than loaded, because `tomllib` arrived in Python 3.11 and this
        project supports 3.10.

    Returns:
        List of version strings, in the order they appear.
    """
    return re.findall(r'^version = "([^"]+)"', PROJECT.read_text(encoding='utf-8'), re.M)


def test_the_declared_versions_agree():
    """Poetry's version and commitizen's must match.

    Notes:
        They are written separately, so bumping one and not the other leaves the app
        reporting a version no release was ever cut under.
    """
    versions = get_declared_versions()
    assert versions, 'no version is declared in pyproject.toml'
    assert len(set(versions)) == 1, (
        f'pyproject.toml declares more than one version: {versions}')


def test_the_changelog_covers_the_declared_version():
    """The changelog's newest entry must name the version being shipped."""
    version = get_declared_versions()[0]
    first = CHANGELOG.read_text(encoding='utf-8').splitlines()[0]
    assert first.startswith(f'## v{version} '), (
        f'pyproject.toml declares {version}, but the changelog opens with: {first!r}')


def test_the_update_check_asks_about_this_fork():
    """Updates must be checked against this repository.

    Notes:
        The check compares this version against the newest release of whichever
        repository it asks. Pointed at the project this was forked from, it compares
        against releases this fork will never match, and reports every build as out
        of date forever.
    """
    source = GUI.read_text(encoding='utf-8')
    urls = re.findall(r'https://api\.github\.com/repos/([^/]+/[^/"]+)/releases', source)
    assert urls, 'src/gui/app.py no longer checks for releases'
    for repo in urls:
        assert repo == REPOSITORY, (
            f'The update check asks about {repo}, not {REPOSITORY}, so every build '
            f'of this fork reports itself out of date.')
