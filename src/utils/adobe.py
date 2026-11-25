"""
* Utils: Adobe Photoshop
"""
# Standard Library
from _ctypes import COMError, ArgumentError
from contextlib import suppress
from ctypes import c_uint32
from functools import cache, cached_property
from os import environ
from typing import Union, Any, Optional, TypedDict, Callable
import winreg

# Third Party
from comtypes import GUID
from comtypes.client.dynamic import _Dispatch as FullyDynamicDispatch
from comtypes.client.lazybind import Dispatch
from comtypes.typeinfo import ITypeInfo, LoadRegTypeLib, TKIND_DISPATCH
from packaging.version import Version
from photoshop.api import (
    ActionDescriptor,
    ActionReference,
    Application,
    DialogModes,
    PhotoshopPythonAPIError,
    Units)
from photoshop.api._artlayer import ArtLayer
from photoshop.api._core import Photoshop
from photoshop.api._document import Document
from photoshop.api._layerSet import LayerSet
from photoshop.api.constants import PHOTOSHOP_VERSION_MAPPINGS
from win32api import FormatMessage

# Local Imports
from src._state import AppEnvironment
from src.utils.ps_version import (
    check_version_requirement,
    get_photoshop_version_year,
    normalize_photoshop_version,
    parse_photoshop_version,
    sort_photoshop_app_ids,
    PS_VERSION_GENERATIVE_FILL,
    PS_VERSION_MAPPINGS,
    PS_VERSION_TARGET_TEXT_REPLACE,
    PS_VERSION_WEBP)

"""
* Types & Definitions
"""

# Common Layer Objects
LayerContainer = LayerSet, Document, Dispatch
LayerObject = LayerSet, ArtLayer, Dispatch

# Common Layer Types
LayerContainerTypes = Union[LayerSet, Document, Dispatch]
LayerObjectTypes = Union[ArtLayer, LayerSet, Dispatch]

# Common Photoshop Exceptions
PS_EXCEPTIONS = (
    PhotoshopPythonAPIError,
    ArgumentError,
    COMError,
    AttributeError,
    IndexError,
    KeyError,
    ValueError,
    TypeError,
    OSError
)

PS_ERROR_CODES: dict[int: str] = {
    # --> COMError Messages that contain a message string
    # Response: "The message filter indicated that the application is busy."
    -2147417846: "Photoshop is currently busy, close any dialog boxes and stop any pending actions.",
    # Response: "The remote procedure call failed."
    -2147023170: "Unable to make connection with Photoshop, please check the FAQ for solutions.",
    # Response: "Invalid index."
    -2147352565: "Failed to load a PSD template or other file, ensure template file isn't corrupted "
                 "and that you have allocated enough scratch disk space and RAM to Photoshop.",
    # Response: "Exception occurred."
    -2147352567: "Photoshop does not appear to be installed. If Photoshop is installed, check the FAQ for solutions.",

    # --> COMError Messages that don't contain a message string, but have been investigated
    # Reference: https://docs.google.com/document/d/1j5xkWCWeHEFUZUaVtF59ccvAm9zTFsZ1qJcmFsXvkCM
    -2147220261: "Invalid data type passed to action descriptor function.",
    # Reference: https://docs.google.com/document/d/1LWXWyMa1kXAcGp4mDBZlpvqIgaR5jlk-H6j7uaKvOvI
    -2147213497: "Tried to transform, select, or translate an empty layer.",
    # Reference: https://docs.google.com/document/d/1mMeqi2lSaq2oUm1khl9rC0k9QLSI556a6m-MmLk19nw
    -2147212704: "Action descriptor or layer object key/property is missing.",
    # Reference: https://docs.google.com/document/d/1Oz69nNO0jR9qBbhjv3SVlMmk8iRnZY1LG7VaX7pqB-U
    -2147220262: "Photoshop tried to load a PSD template or file that doesn't exist.",

    # --> COMError Messages that don't contain a message string, but have been identified with testing
    # Test case: Pass a value to layer.textItem.color that isn't a SolidColor object
    -2147220279: "Wrong type of value passed to a Photoshop object property.",
    # Test case: Try to access the textItem property of a layer that isn't a TextLayer
    # Also: Observed when accessing the textItem property of a layer that contains an uninstalled font
    -2147213327: "Tried to interact with a text layer that is rasterized or has an uninstalled font.",
    # Test case: Delete a layer object, then try to delete it again.
    -2147213404: "Tried to delete a layer that doesn't exist."
}


# Layer bounds: left, top, right, bottom
LayerBounds = tuple[int, int, int, int]


class LayerDimensions(TypedDict):
    """Calculated layer dimension info for a layer."""
    width: int
    height: int
    center_x: int
    center_y: int
    left: int
    right: int
    top: int
    bottom: int


"""
* Photoshop Version Support
"""

# Extend the release year -> COM program ID mappings bundled with `photoshop-python-api`,
# which only cover the releases known when that package was published. Existing entries
# are left untouched.
for _year, _app_id in PS_VERSION_MAPPINGS.items():
    PHOTOSHOP_VERSION_MAPPINGS.setdefault(_year, _app_id)


"""
* Photoshop Type Information
"""

# Adobe Photoshop Object Library, shipped in 'Required/Plug-ins/Extensions/ScriptingSupport.8li'
PS_TYPE_LIBRARY = GUID('{E891EE9A-D0AE-4CB4-8871-F92C0109F18E}')


@cache
def get_application_typeinfo() -> Optional[ITypeInfo]:
    """Returns the type information for Photoshop's Application interface, if the Photoshop
    Object Library is registered with Windows.

    Notes:
        Photoshop 2027 answers 'Library not registered' when its Application object is asked
        for type information, even with the library registered. Without it, comtypes falls
        back to a fully dynamic wrapper which can't look up collection items by name, and
        calls methods as property reads. Every other object reports its type normally.
    """
    with suppress(Exception):
        lib = LoadRegTypeLib(PS_TYPE_LIBRARY, 1, 0)
        for i in range(lib.GetTypeInfoCount()):
            info = lib.GetTypeInfo(i)
            if info.GetDocumentation(-1)[0] == '_Application' and info.GetTypeAttr().typekind == TKIND_DISPATCH:
                return info
    return None


def with_application_typeinfo(app: Any) -> Any:
    """Gives a fully dynamic Photoshop Application object the type information Photoshop
    failed to provide, see `get_application_typeinfo`. Other objects are returned unchanged."""
    if not isinstance(app, FullyDynamicDispatch):
        return app
    try:
        app._comobj.GetTypeInfo(0)
        return app
    except COMError:
        info = get_application_typeinfo()
        return Dispatch(app._comobj, info) if info else app


# Applies to every connection `photoshop-python-api` opens, including the ones each document
# and layer object opens for itself to run JavaScript.
_get_application_object = Photoshop._get_application_object
Photoshop._get_application_object = lambda self, versions=None: with_application_typeinfo(
    _get_application_object(self, versions))


"""
* Dynamic Dispatch Support
"""


PS_METHOD_NAMES: tuple[str, ...] = (
    'Flatten', 'add', 'adjustBrightnessContrast', 'adjustColorBalance', 'adjustCurves',
    'adjustLevels', 'apply', 'applyAddNoise', 'applyAverage', 'applyBlur', 'applyBlurMore',
    'applyClouds', 'applyCustomFilter', 'applyDeInterlace', 'applyDespeckle',
    'applyDifferenceClouds', 'applyDiffuseGlow', 'applyDisplace', 'applyDustAndScratches',
    'applyGaussianBlur', 'applyGlassEffect', 'applyHighPass', 'applyLensBlur',
    'applyLensFlare', 'applyMaximum', 'applyMedianNoise', 'applyMinimum', 'applyMotionBlur',
    'applyNTSC', 'applyOceanRipple', 'applyOffset', 'applyPinch', 'autoCount', 'batch',
    'changeMode', 'charIDToTypeID', 'clear', 'close', 'contract', 'convertProfile',
    'convertToShape', 'copy', 'createPath', 'crop', 'cut', 'delete', 'deleteMeasurements',
    'deselect', 'doAction', 'doJavaScript', 'duplicate', 'erase', 'eraseCustomOptions',
    'executeAction', 'executeActionGet', 'expand', 'export', 'exportMeasurements', 'feather',
    'featureEnabled', 'fill', 'fromStream', 'getBoolean', 'getClass', 'getContainer',
    'getCustomOptions', 'getData', 'getDesiredClass', 'getDouble', 'getEnumeratedType',
    'getEnumeratedValue', 'getEnumerationType', 'getEnumerationValue', 'getForm',
    'getIdentifier', 'getIndex', 'getInteger', 'getKey', 'getLargeInteger', 'getList',
    'getObjectType', 'getObjectValue', 'getPath', 'getReference', 'getString', 'getType',
    'getUnitDoubleType', 'getUnitDoubleValue', 'grow', 'hasKey', 'invert', 'isEqual',
    'isQuicktimeAvailable', 'item', 'link', 'load', 'makeWorkPath', 'merge',
    'mergeVisibleLayers', 'move', 'open', 'openDialog', 'posterize', 'printOneCopy', 'purge',
    'putBoolean', 'putClass', 'putCustomOptions', 'putData', 'putDouble', 'putEnumerated',
    'putIdentifier', 'putIndex', 'putInteger', 'putLargeInteger', 'putList', 'putName',
    'putObject', 'putOffset', 'putPath', 'putProperty', 'putReference', 'putString',
    'putUnitDouble', 'rasterize', 'rasterizeAllLayers', 'recapture', 'recordMeasurements',
    'refresh', 'remove', 'removeAll', 'resetfromComp', 'resize', 'resizeBoundary',
    'resizeImage', 'revealAll', 'rotate', 'rotateBoundary', 'save', 'saveAs', 'select',
    'selectBorder', 'similar', 'smooth', 'splitChannels', 'store', 'stringIDToTypeID',
    'stroke', 'toSteadm', 'toolSupportsBrushes', 'toolSupportsPresets', 'translate',
    'translateBoundary', 'trap', 'trim', 'typeIDToCharID', 'typeIDToStringID', 'unlink')


def flag_photoshop_methods(obj: Any) -> Any:
    """Tells `comtypes` which of a COM object's names are methods rather than properties.

    Notes:
        `comtypes` reads a type library to tell a method from a property. Photoshop
        doesn't always provide one, and `comtypes` then falls back to a dispatch which
        guesses: it fetches the name as a property, and treats the name as a method only
        if that fails in one of a few specific ways. Photoshop runs the method with no
        arguments instead, so the guess lands anywhere between an exception and a quiet
        `None`, which fails later as:

            TypeError: 'NoneType' object is not callable

        `photoshop-python-api` flags the methods it knows about, but a class only flags
        its own, and the lists have holes: `ArtLayer` never flags `resize`, `rotate` or
        `translate`, all of which this project calls. Flagging every known name on every
        object closes the holes, and is safe to do: an unknown name still fails on
        `IDispatch::GetIDsOfNames` before the flag is ever consulted.

    Args:
        obj: COM object, or anything else, in which case nothing is done.

    Returns:
        The object it was given.
    """
    if isinstance(obj, FullyDynamicDispatch):
        with suppress(Exception):
            obj._FlagAsMethod(*PS_METHOD_NAMES)
    return obj


_dynamic_dispatch_init = FullyDynamicDispatch.__init__


def _init_dynamic_dispatch(self: FullyDynamicDispatch, *args, **kwargs) -> None:
    """Creates a guessing dispatch, with Photoshop's methods already flagged.

    Notes:
        Every COM object `comtypes` hands back passes through here. A dispatch returned
        from a call is built by the VARIANT conversion in `comtypes.automation`, which
        routes it through `comtypes.client.dynamic.Dispatch`, so an ActionDescriptor
        returned by `executeActionGet` arrives the same way the application object does.

        That makes this the one place where every object can be told which of its names
        are methods. Flagging objects individually can't cover the ones which are never
        wrapped, e.g.:

            desc = APP.executeActionGet(ref)
            layer_fx = desc.getObjectValue(sID('layerEffects'))

        Both descriptors are raw COM objects, and `getObjectValue` would be fetched as
        a property on the first of them.

        This applies to every COM object in the process, not just Photoshop's, which is
        the right trade here: Photoshop is the only COM server this app talks to.
    """
    _dynamic_dispatch_init(self, *args, **kwargs)
    flag_photoshop_methods(self)


FullyDynamicDispatch.__init__ = _init_dynamic_dispatch


def _eval_javascript(
    self: Photoshop,
    javascript: str,
    Arguments: Any = None,
    ExecutionMode: Any = None
) -> str:
    """Instructs Photoshop to execute JavaScript code.

    Notes:
        Replaces the `photoshop-python-api` implementation, which fails outright on any
        install where `comtypes` falls back to its fully dynamic dispatch, i.e. wherever
        the type information above couldn't be supplied either.

        Without a type library that dispatch can't tell a method from a property, so it
        fetches the name as a property first. Photoshop then
        runs `doJavaScript` with no arguments and reports it as a plain 'Exception
        occurred', which `comtypes` doesn't recognise as 'that name is a method', so it
        raises instead of calling it:

            Illegal argument - argument 1
            - Required value is missing

        `photoshop-python-api` works around this by flagging the methods it knows about,
        but only on the object it was handed. Every child object, e.g. a Document, builds
        a second Application object of its own, and that is the one this method calls, so
        it is never flagged. The flag is applied here instead, where the object in use is
        known.

        Omitted arguments are left out of the call rather than passed as `None`, which
        `comtypes` sends as a COM null, not as an absent value.

    Args:
        javascript: JavaScript code to execute.
        Arguments: Arguments to pass to the code, if any.
        ExecutionMode: Debugging mode to execute the code with, if any.

    Returns:
        Result of the executed JavaScript code.
    """
    executor = self.adobe if self._has_parent else self.app
    if isinstance(executor, FullyDynamicDispatch):
        executor._FlagAsMethod('doJavaScript')
    args = [n for n in (Arguments, ExecutionMode) if n is not None]
    return executor.doJavaScript(javascript, *args)


# Replace the implementation on the base class, covering every Photoshop object which
# inherits it, e.g. `Document.activeLayer` asks Photoshop for the active layer's type
# this way on every single lookup
Photoshop.eval_javascript = _eval_javascript


"""
* Util Classes
"""


class ApplicationHandler(Application):
    """Wrapper for the Photoshop Application class."""

    def __init__(self, env: Optional[AppEnvironment] = None):

        # Normalize the requested version, checking the app environment first
        version = normalize_photoshop_version(env.PS_VERSION if env else None)
        version = version or normalize_photoshop_version(environ.get('PS_VERSION'))

        # `photoshop-python-api` reads this variable before the version passed to it
        if version:
            environ['PS_VERSION'] = version

        super().__init__(version=version)
        self._env = env

        # Set error dialog state
        with suppress(Exception):
            self.displayDialogs = DialogModes.DisplayErrorDialogs if (
                env.PS_ERROR_DIALOG
            ) else DialogModes.DisplayNoDialogs

    """
    * Handler Properties
    """

    @cached_property
    def _env(self) -> Optional[AppEnvironment]:
        """AppEnvironment: Global app environment object."""
        return

    def is_error_dialog_enabled(self) -> bool:
        """bool: Whether to allow error dialogs, defined in app environment object."""
        if self._env:
            return self._env.PS_ERROR_DIALOG
        return False

    """
    * Version Discovery
    """

    def _get_photoshop_versions(self) -> list[str]:
        """Retrieves the COM program ID of each Photoshop install listed in the Windows
        registry, ordered from newest release to oldest.

        Notes:
            Overrides the `photoshop-python-api` implementation, which orders the ID's as
            strings. String ordering can rank an older install above a newer one, e.g. the
            Photoshop CS6 ID '60' would be chosen over the Photoshop 2025 ID '190'.

        Returns:
            List of Photoshop COM program ID's, with a blank ID as a final fallback.
        """
        app_ids: list[str] = []
        with suppress(Exception):
            key = self._open_key(self._reg_path)
            app_ids = [winreg.EnumKey(key, i).split('.')[0] for i in range(winreg.QueryInfoKey(key)[0])]
        if not app_ids:
            self._logger.debug('Unable to find Photoshop version number in HKEY_LOCAL_MACHINE registry!')

        # Newest release first, version-less program ID as a final fallback
        return [*sort_photoshop_app_ids(app_ids), '']


class PhotoshopHandler(ApplicationHandler):
    """Wrapper for a single global Photoshop Application object equipped with soft loading,
    caching mechanisms, environment settings, and more."""
    DIMS_1200 = (3264, 4440)
    DIMS_800 = (2176, 2960)
    DIMS_600 = (1632, 2220)
    _version: Optional[Version] = None
    _instance = None

    def __new__(cls, env: Optional[Any] = None) -> 'PhotoshopHandler':
        """Always return the same Photoshop Application instance on successive calls.

        Args:
            env (AppEnvironment): Global app environment containing relevant env variables.

        Returns:
            The existing or newly created PhotoshopHandler instance.
        """
        # Use existing Photoshop instance or create new one
        if cls._instance is None:
            try:
                cls._instance = super().__new__(cls)
            except PS_EXCEPTIONS:
                cls._instance = super(Photoshop, cls).__new__(cls)

        # Establish the app environment object
        return cls._instance

    """
    * Managing the application object
    """

    def refresh_app(self):
        """Replace the existing Photoshop Application instance with a new one."""
        if not self.is_running():
            try:
                # Load Photoshop
                self._version = None
                super(PhotoshopHandler, self).__init__(env=self._env)
            except Exception as e:
                # Photoshop is either busy or unresponsive
                return OSError(get_photoshop_error_message(e))

        # Measurements assume pixel rulers and point type. Apply these on every refresh, not
        # only when Photoshop is reconnected, since the user may change them between renders.
        try:
            self.preferences.rulerUnits = Units.Pixels
            self.preferences.typeUnits = Units.Points
        except Exception as e:
            return OSError(get_photoshop_error_message(e))
        return

    """
    * Class Methods
    """

    @classmethod
    def is_running(cls) -> bool:
        """Check if the current Photoshop Application instance is still valid."""
        with suppress(Exception):
            _ = cls._instance.version
            return True
        return False

    """
    * Action Descriptor ID Conversions
    """

    @cache
    def charIDToTypeID(self, index: str) -> int:
        """Caching handler for charIDToTypeID.

        Args:
            index: Char ID to convert to Type ID.

        Returns:
            Type ID converted from Char ID.
        """
        return super().charIDToTypeID(index)

    @cache
    def CharIDToTypeID(self, index: str) -> int:
        """Uppercase redirect for charIDToTypeID."""
        return self.charIDToTypeID(index)

    @cache
    def cID(self, index: str) -> int:
        """Shorthand redirect for charIDToTypeID."""
        return self.charIDToTypeID(index)

    @cache
    def typeIDToCharID(self, index: int) -> str:
        """Caching handler for typeIDToCharID.

        Args:
            index: Type ID to convert to Char ID.

        Returns:
            Character representation of Type ID.
        """
        return super().typeIDToCharID(index)

    @cache
    def t2c(self, index: int) -> str:
        """Shorthand redirect for typeIDToCharID."""
        return self.typeIDToCharID(index)

    """
    * String ID Conversions
    """

    @cache
    def stringIDToTypeID(self, index: str) -> int:
        """Caching handler for stringIDToTypeID.

        Args:
            index: String ID to convert to Type ID.

        Returns:
            Type ID converted from string ID.
        """
        return super().stringIDToTypeID(index)

    @cache
    def StringIDToTypeID(self, index: str) -> int:
        """Uppercase redirect for stringIDTotypeID."""
        return self.stringIDToTypeID(index)

    @cache
    def sID(self, index: str) -> int:
        """Shorthand redirect for stringIDToTypeID."""
        return self.stringIDToTypeID(index)

    @cache
    def typeIDToStringID(self, index: int) -> str:
        """Caching handler for typeIDToStringID.

        Args:
            index: Type ID to convert to String ID.

        Returns:
            str: String representation of Type ID.
        """
        return super().typeIDToStringID(index)

    @cache
    def t2s(self, index: int) -> str:
        """Shorthand redirect for typeIDToStringID."""
        return self.typeIDToStringID(index)

    """
    * String / Char ID Conversions
    """

    @cache
    def charIDToStringID(self, index: int) -> str:
        """Converts a Char ID to a String ID.

        Args:
            index: Char ID to convert to String ID.

        Returns:
            str: String representation of Char ID.
        """
        return self.typeIDToStringID(
            self.charIDToTypeID(index))

    @cache
    def stringIDToCharID(self, index: int) -> str:
        """Converts a String ID to a Char ID.

        Args:
            index: String ID to convert to Char ID.

        Returns:
            str: Character representation of String ID.
        """
        return self.typeIDToCharID(
            self.stringIDToTypeID(index))

    """
    * Executing Action Descriptors
    """

    def executeAction(
        self, event_id: int,
        descriptor: ActionDescriptor,
        dialogs: DialogModes = DialogModes.DisplayNoDialogs
    ) -> Any:
        """Middleware to allow all dialogs when an error occurs upon calling executeAction in development mode.

        Args:
            event_id: Action descriptor event ID.
            descriptor: Main action descriptor tree to execute.
            dialogs: DialogMode which governs whether to display dialogs.

        Returns:
            Result of the action descriptor execution.
        """
        if self.is_error_dialog_enabled():
            # Allow error dialogs if enabled in the app environment
            return super().executeAction(event_id, descriptor, DialogModes.DisplayErrorDialogs)
        return super().executeAction(event_id, descriptor, dialogs)

    def ExecuteAction(
            self, event_id: int,
            descriptor: ActionDescriptor,
            dialogs: DialogModes = DialogModes.DisplayNoDialogs
    ) -> Any:
        """Utility definition rerouting to original `executeAction`."""
        self.executeAction(event_id, descriptor, dialogs)

    """
    * Version Checks
    """

    def get_version_number(self) -> Optional[Version]:
        """Gets the version number reported by the running Photoshop application.

        Returns:
            Parsed version number, e.g. 26.1.0 for Photoshop 2025, or None if Photoshop
                isn't reachable or reported a version that couldn't be parsed.
        """
        if self._version is None:
            self._version = parse_photoshop_version(self.version)
        return self._version

    def get_version_year(self) -> Optional[str]:
        """Gets the release year of the running Photoshop application.

        Returns:
            Release year, e.g. '2025', or None if the version couldn't be determined.
        """
        return get_photoshop_version_year(self.get_version_number())

    def supports_target_text_replace(self) -> bool:
        """bool: Checks if Photoshop version supports targeted text replacement."""
        return self.version_meets_requirement(PS_VERSION_TARGET_TEXT_REPLACE)

    def supports_webp(self) -> bool:
        """bool: Checks if Photoshop version supports WEBP files."""
        return self.version_meets_requirement(PS_VERSION_WEBP)

    def supports_generative_fill(self) -> bool:
        """bool: Checks if Photoshop version supports Generative Fill."""
        return self.version_meets_requirement(PS_VERSION_GENERATIVE_FILL)

    def version_meets_requirement(self, value: str) -> bool:
        """Checks if Photoshop version meets or exceeds required value.

        Args:
            value: Minimum version string required, e.g. '23.2.0'.

        Returns:
            True if the running version meets the requirement, otherwise False. Assumes
                the requirement is met when the version can't be determined, so that a
                future release reporting an unexpected version string isn't mistaken
                for an unsupported one.
        """
        return check_version_requirement(self.get_version_number(), value)

    """
    * Dimensions
    """

    @cache
    def scale_by_dpi(self, value: Union[int, float]) -> int:
        """Scales a value by comparing document DPI to ideal DPI.

        Args:
            value: Integer or float value to adjust by DPI ratio.

        Returns:
            Adjusted value as an integer.
        """
        return int((self.activeDocument.width / 3264) * value)


class ReferenceLayer(ArtLayer):
    """A static ArtLayer whose properties such as width or height are not going to change. Most often
    used as a reference to position or size other layers."""

    def __init__(self, parent: Any = None, app: PhotoshopHandler = None):
        self._global_app = app if app else PhotoshopHandler()
        super().__init__(parent=parent)

    """
    * API Methods
    """

    def duplicate(self, relativeObject=None, insertionLocation=None):
        """Duplicates the layer and returns it as a `ReferenceLayer` object."""
        return ReferenceLayer(self.app.duplicate(relativeObject, insertionLocation))

    """
    * Cached Conversions
    """

    @cache
    def sID(self, index: str) -> int:
        """Caching handler for stringIDToTypeID on the global application object.

        Args:
            index: String ID to convert to Type ID.

        Returns:
            Type ID converted from string ID.
        """
        return self._global_app.stringIDToTypeID(index)

    """
    * Layer Properties
    """

    @cached_property
    def id(self) -> int:
        """int: This layer's ID (cached)."""
        return self.app.id

    @cached_property
    def action_getter(self) -> ActionReference:
        """Gets action descriptor info object for this layer.

        Returns:
            Action descriptor info object about the layer.
        """
        ref = ActionReference()
        ref.putIdentifier(self.sID('layer'), self.id)
        return self._global_app.executeActionGet(ref)

    """
    * Layer Bounds
    """

    @cached_property
    def bounds(self) -> LayerBounds:
        """LayerBounds: Bounds of the layer (left, top, right, bottom)."""
        return self.app.bounds

    @cached_property
    def bounds_no_effects(self) -> LayerBounds:
        """LayerBounds: Bounds of the layer (left, top, right, bottom) without layer effects applied."""
        with suppress(Exception):
            d = self.action_getter
            try:
                # Try getting bounds no effects
                bounds = d.getObjectValue(self.sID('boundsNoEffects'))
            except PS_EXCEPTIONS:
                # Try getting bounds
                bounds = d.getObjectValue(self.sID('bounds'))
            return (
                bounds.getInteger(self.sID('left')),
                bounds.getInteger(self.sID('top')),
                bounds.getInteger(self.sID('right')),
                bounds.getInteger(self.sID('bottom')))
        # Fallback to layer object bounds property
        return self.bounds

    """
    * Layer Dimensions
    """

    @cached_property
    def dims(self) -> type[LayerDimensions]:
        """LayerDimensions: Returns dimensions of the layer (cached), including:
            - bounds (left, right, top, bottom)
            - height
            - width
            - center_x
            - center_y
        """
        return self.get_dimensions_from_bounds(self.bounds)

    @cached_property
    def dims_no_effects(self) -> type[LayerDimensions]:
        """LayerDimensions: Returns dimensions of the layer (cached) without layer effects applied, including:
            - bounds (left, right, top, bottom)
            - height
            - width
            - center_x
            - center_y
        """
        return self.get_dimensions_from_bounds(self.bounds_no_effects)

    """
    * Utility Methods
    """

    @staticmethod
    def get_dimensions_from_bounds(bounds) -> type[LayerDimensions]:
        """Compute width and height based on a set of bounds given.

        Args:
            bounds: List of bounds given.

        Returns:
            Dict containing height, width, and positioning locations.
        """
        width = int(bounds[2] - bounds[0])
        height = int(bounds[3] - bounds[1])
        return LayerDimensions(
            width=width,
            height=height,
            center_x=round((width / 2) + bounds[0]),
            center_y=round((height / 2) + bounds[1]),
            left=int(bounds[0]), right=int(bounds[2]),
            top=int(bounds[1]), bottom=int(bounds[3]))


"""
* Utility Decorators
"""


def try_photoshop(func) -> Callable:
    """Decorator to handle trying to run a Photoshop action but allowing exceptions to fail silently.

    Args:
        func: Function being wrapped.

    Returns:
        The wrapped function.
    """
    def wrapper(self, *args, **kwargs):
        try:
            result = func(self, *args, **kwargs)
            return result
        except PS_EXCEPTIONS:
            return
    return wrapper


"""
* Utility Funcs
"""


def get_photoshop_error_message(err: Exception) -> str:
    """Gets a user-facing error message based on a given Photoshop access exception.

    Args:
        err: Exception object containing the reason an action failed.

    Returns:
        Proper user response for this exception.
    """
    return (
        "Photoshop is currently busy, close any dialogs and stop any actions.\n"
    ) if 'busy' in str(err).lower() else (
        "Photoshop does not appear to be installed on your system.\n"
        "Please close Proxyshop and install a fresh copy of Photoshop,\n"
        "if Photoshop is installed, view the FAQ for troubleshooting.\n"
    )


def get_com_error(signed_int: int) -> str:
    """Check for an error message for both the signed and unsigned version of a COMError code (HRESULT).

    Args:
        signed_int: Signed integer representing a COMError exception.

    Returns:
        The string error message associated with this COMError code.
    """
    try:
        err = FormatMessage(signed_int)
    except Exception as e:
        try:
            unsigned_int = c_uint32(signed_int).value
            err = FormatMessage(unsigned_int) or e.args[2]
        except Exception as e:
            err = e.args[2]
    return err
