"""
* Tests: Render Failure Feedback

When no card can be rendered the app stops before Photoshop is involved, so there is no
exception and nothing reached the log. The console said:

    Failed to render all cards!

which describes a render that never started, named no cause the user could act on, and
vanished with the window. The most common reason is that the templates aren't where the
app looked, because they are resolved against the working directory and a shortcut
pointing at a second copy of the project finds none of them.

The GUI can't be imported here, it pulls in Kivy and the Windows Photoshop stack, so
the pieces are compiled out of the source and checked on their own.
"""
# Standard Library
import ast
from contextlib import suppress
from pathlib import Path
import sys
import types

REPO = Path(__file__).parents[1]
APP = REPO / 'src' / 'gui' / 'app.py'
CONSOLE = REPO / 'src' / 'gui' / 'console.py'


def load_function(path: Path, name: str, namespace: dict) -> object:
    """Compiles one function out of a module which can't be imported here.

    Args:
        path: Module to read.
        name: Function to compile, at module level or inside a class.
        namespace: Names the function needs in order to run.

    Returns:
        The compiled function.
    """
    tree = ast.parse(path.read_text(encoding='utf-8'), filename=str(path))
    found = next(
        (n for n in ast.walk(tree) if isinstance(n, ast.FunctionDef) and n.name == name), None)
    assert found, f'{name} is no longer defined in {path.name}'

    # Decorators can't be resolved out of context, and none of them change the body
    found.decorator_list = []
    module = types.ModuleType(f'loaded_{name}')
    module.__dict__.update(namespace)
    sys.modules[f'loaded_{name}'] = module
    exec(compile(ast.Module(body=[found], type_ignores=[]), str(path), 'exec'), module.__dict__)
    return getattr(module, name)


"""
* Stripping console markup
"""


def test_color_tags_are_stripped_from_logged_messages():
    """A message written to the log must not carry the console's colour markup."""
    strip = load_function(CONSOLE, 'strip_color_tags', {
        'COLOR_TAGS': __import__('re').compile(r'\[/?(?:b|i|color)(?:=[^]]*)?]')})
    assert strip('[b][color=#ff0000]Not installed[/color][/b] - [i]no file[/i]') == (
        'Not installed - no file')


def test_plain_text_is_left_alone():
    """Text without markup must pass through unchanged, Windows paths included."""
    strip = load_function(CONSOLE, 'strip_color_tags', {
        'COLOR_TAGS': __import__('re').compile(r'\[/?(?:b|i|color)(?:=[^]]*)?]')})
    path = r'C:\Users\Phil\Projects\Proxyshop-MoxProxies\templates'
    assert strip(path) == path


"""
* Describing where templates are read from
"""


def describe(directory: Path) -> str:
    """Runs `describe_missing_templates` against a given templates directory.

    Args:
        directory: Directory the app should report as its templates folder.

    Returns:
        The message produced.
    """
    func = load_function(APP, 'describe_missing_templates', {
        'suppress': suppress,
        'PATH': types.SimpleNamespace(TEMPLATES=directory),
        'msg_bold': lambda m: m,
        'msg_italics': lambda m: m})
    return func()


def test_the_message_names_the_directory_it_searched(tmp_path):
    """The user must be told which folder was searched.

    Notes:
        This is what separates 'nothing is installed' from 'the app was launched from
        the wrong copy of the project', which look identical from the error alone.
    """
    assert str(tmp_path) in describe(tmp_path)


def test_an_empty_directory_reports_no_templates(tmp_path):
    """A folder with no templates must say so, rather than leave it to be inferred."""
    assert '0 template file(s) found' in describe(tmp_path)


def test_installed_templates_are_counted(tmp_path):
    """Templates which are present must be counted, so a miscount is visible."""
    (tmp_path / 'normal.psd').touch()
    (tmp_path / 'borderless-vector.psd').touch()
    (tmp_path / 'notes.txt').touch()
    assert '2 template file(s) found' in describe(tmp_path)


def test_a_missing_directory_does_not_raise(tmp_path):
    """A templates folder which doesn't exist must still produce the message.

    Notes:
        This runs while reporting another failure, so raising here would replace the
        explanation with an unrelated error.
    """
    message = describe(tmp_path / 'does-not-exist')
    assert '0 template file(s) found' in message


"""
* The failure report itself
"""


def test_the_report_does_not_claim_a_render_happened():
    """The message must not describe a render which never started."""
    source = APP.read_text(encoding='utf-8')
    assert 'Failed to render all cards!' not in source, (
        'The all-failed message still reports a render failure, but this runs before '
        'anything is sent to Photoshop.')


def test_the_report_reaches_the_log():
    """The report must be recorded, not only shown.

    Notes:
        Nothing raises on this path, so without this the only record is the console
        output, which is gone once the window closes. Users are asked for the log and
        find nothing in it.
    """
    tree = ast.parse(APP.read_text(encoding='utf-8'), filename=str(APP))
    render_all = next(
        (n for n in ast.walk(tree)
         if isinstance(n, ast.FunctionDef) and n.name == 'render_all'), None)
    assert render_all, 'render_all is no longer defined in src/gui/app.py'

    logged = [
        n for n in ast.walk(render_all)
        if isinstance(n, ast.Call) and isinstance(n.func, ast.Attribute)
        and n.func.attr == 'log_message']
    assert logged, (
        'render_all never calls log_message, so a run where every card failed leaves '
        'nothing in the log.')
