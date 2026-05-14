#!/usr/bin/env python3
"""
MCP Server for CATIA V5-6R2020.

Provides tools to interact with CATIA V5 via COM automation (pywin32).
CATIA V5 must be running before using any tool. Call catia_connect first.

Tested with: CATIA V5-6R2020 Student Edition on Windows.
"""

import asyncio
import concurrent.futures
import json
import sys
from typing import Optional, Any

from pydantic import BaseModel, Field, ConfigDict
from mcp.server.fastmcp import FastMCP

try:
    import pythoncom
    import win32com.client
    WIN32_AVAILABLE = True
except ImportError:
    WIN32_AVAILABLE = False

mcp = FastMCP("catia_v5_mcp")

# Single-threaded executor — CATIA's COM interface is STA (Single-Threaded
# Apartment). All COM calls must happen on the same thread that called
# CoInitialize, so we pin everything to one dedicated worker thread.
_com_executor = concurrent.futures.ThreadPoolExecutor(
    max_workers=1, thread_name_prefix="catia-com"
)
_catia_app = None  # set on the COM thread; never touch from other threads


# ─── COM-thread helpers ───────────────────────────────────────────────────────

def _get_catia():
    """Return the cached CATIA Application COM object, connecting if needed."""
    global _catia_app
    pythoncom.CoInitialize()          # no-op if already initialised on this thread
    if _catia_app is None:
        try:
            _catia_app = win32com.client.GetActiveObject("CATIA.Application")
        except Exception as exc:
            raise RuntimeError(
                "CATIA V5 is not running. Please start CATIA V5 first, "
                f"then call catia_connect. Detail: {exc}"
            )
    return _catia_app


def _doc_by_name(catia, name: Optional[str]):
    """Return the named document, or the active document when name is None."""
    if name:
        return catia.Documents.Item(name)
    return catia.ActiveDocument


def _safe_str(obj, attr: str, default: str = "") -> str:
    try:
        return getattr(obj, attr) or default
    except Exception:
        return default


# ─── COM-thread functions (all synchronous; run inside _com_executor) ─────────

def _com_connect() -> str:
    global _catia_app
    pythoncom.CoInitialize()
    _catia_app = win32com.client.GetActiveObject("CATIA.Application")
    return json.dumps({
        "status": "connected",
        "name": _catia_app.Name,
        "documents_open": _catia_app.Documents.Count,
    }, indent=2)


def _com_get_app_info() -> str:
    catia = _get_catia()
    info: dict = {
        "name": catia.Name,
        "documents_count": catia.Documents.Count,
        "visible": catia.Visible,
        "active_document": None,
    }
    try:
        info["active_document"] = catia.ActiveDocument.Name
    except Exception:
        pass
    return json.dumps(info, indent=2)


def _com_list_documents() -> str:
    catia = _get_catia()
    docs = catia.Documents
    rows = []
    for i in range(1, docs.Count + 1):
        doc = docs.Item(i)
        rows.append({
            "index": i,
            "name": doc.Name,
            "full_path": doc.FullName,
            "type": doc.Type,
            "saved": doc.Saved,
        })
    return json.dumps({"count": len(rows), "documents": rows}, indent=2)


def _com_open_document(path: str) -> str:
    catia = _get_catia()
    doc = catia.Documents.Open(path)
    return json.dumps({
        "status": "opened",
        "name": doc.Name,
        "full_path": doc.FullName,
        "type": doc.Type,
    }, indent=2)


def _com_new_part(part_number: Optional[str]) -> str:
    catia = _get_catia()
    doc = catia.Documents.Add("Part")
    part = doc.Part
    if part_number:
        part.PartNumber = part_number
    return json.dumps({
        "status": "created",
        "name": doc.Name,
        "part_number": part.PartNumber,
    }, indent=2)


def _com_new_product(part_number: Optional[str]) -> str:
    catia = _get_catia()
    doc = catia.Documents.Add("Product")
    product = doc.Product
    if part_number:
        product.PartNumber = part_number
    return json.dumps({
        "status": "created",
        "name": doc.Name,
        "part_number": product.PartNumber,
    }, indent=2)


def _com_save_document(doc_name: Optional[str]) -> str:
    catia = _get_catia()
    doc = _doc_by_name(catia, doc_name)
    doc.Save()
    return json.dumps({"status": "saved", "name": doc.Name, "path": doc.FullName}, indent=2)


def _com_save_document_as(path: str, doc_name: Optional[str]) -> str:
    catia = _get_catia()
    doc = _doc_by_name(catia, doc_name)
    doc.SaveAs(path)
    return json.dumps({"status": "saved", "name": doc.Name, "path": doc.FullName}, indent=2)


def _com_close_document(doc_name: Optional[str], save: bool) -> str:
    catia = _get_catia()
    doc = _doc_by_name(catia, doc_name)
    name = doc.Name
    if save and not doc.Saved:
        doc.Save()
    doc.Close()
    return json.dumps({"status": "closed", "name": name}, indent=2)


def _com_activate_document(doc_name: str) -> str:
    catia = _get_catia()
    doc = catia.Documents.Item(doc_name)
    doc.Activate()
    return json.dumps({"status": "activated", "name": doc.Name}, indent=2)


def _com_get_part_info(doc_name: Optional[str]) -> str:
    catia = _get_catia()
    doc = _doc_by_name(catia, doc_name)
    if doc.Type != "Part":
        raise ValueError(f"'{doc.Name}' is a '{doc.Type}' document, not a Part.")
    part = doc.Part
    bodies = [
        {"index": i, "name": part.Bodies.Item(i).Name}
        for i in range(1, part.Bodies.Count + 1)
    ]
    return json.dumps({
        "document": doc.Name,
        "part_number": _safe_str(part, "PartNumber"),
        "revision": _safe_str(part, "Revision"),
        "description": _safe_str(part, "Description"),
        "nomenclature": _safe_str(part, "Nomenclature"),
        "bodies_count": part.Bodies.Count,
        "bodies": bodies,
        "parameters_count": part.Parameters.Count,
    }, indent=2)


def _com_get_parameters(doc_name: Optional[str], filter_name: Optional[str]) -> str:
    catia = _get_catia()
    doc = _doc_by_name(catia, doc_name)
    if doc.Type == "Part":
        params = doc.Part.Parameters
    elif doc.Type == "Product":
        params = doc.Product.Parameters
    else:
        raise ValueError(f"Parameters not available for document type '{doc.Type}'.")

    rows = []
    for i in range(1, params.Count + 1):
        try:
            p = params.Item(i)
            name = p.Name
            if filter_name and filter_name.lower() not in name.lower():
                continue
            try:
                value = p.Value
            except Exception:
                try:
                    value = p.ValueAsString()
                except Exception:
                    value = None
            rows.append({"index": i, "name": name, "value": value,
                         "value_type": type(value).__name__})
        except Exception:
            pass

    return json.dumps({
        "document": doc.Name,
        "total_parameters": params.Count,
        "count": len(rows),
        "parameters": rows,
    }, indent=2)


def _com_set_parameter(param_name: str, value: Any, doc_name: Optional[str]) -> str:
    catia = _get_catia()
    doc = _doc_by_name(catia, doc_name)
    if doc.Type == "Part":
        params = doc.Part.Parameters
    elif doc.Type == "Product":
        params = doc.Product.Parameters
    else:
        raise ValueError(f"Cannot set parameters on document type '{doc.Type}'.")

    param = params.GetItem(param_name)
    old_value = None
    try:
        old_value = param.Value
    except Exception:
        pass
    param.Value = value
    if doc.Type == "Part":
        doc.Part.Update()
    return json.dumps({
        "status": "updated",
        "parameter": param_name,
        "old_value": old_value,
        "new_value": value,
    }, indent=2)


def _com_get_mass_properties(doc_name: Optional[str]) -> str:
    catia = _get_catia()
    doc = _doc_by_name(catia, doc_name)
    if doc.Type != "Part":
        raise ValueError(f"Mass properties require a Part document, got '{doc.Type}'.")
    part = doc.Part
    try:
        spa = doc.GetWorkbench("SPAWorkbench")
        m = spa.GetMassComputation()
        m.AddElement(part)
        m.Compute()
        gravity_center = None
        try:
            gc = m.GravityCenter
            gravity_center = {"x": gc.x, "y": gc.y, "z": gc.z}
        except Exception:
            try:
                gravity_center = list(m.GravityCenter)
            except Exception:
                pass
        return json.dumps({
            "document": doc.Name,
            "mass_kg": m.Mass,
            "volume_m3": m.Volume,
            "volume_cm3": round(m.Volume * 1e6, 6),
            "wet_area_m2": m.WetArea,
            "density_kg_m3": m.Density,
            "gravity_center_m": gravity_center,
        }, indent=2)
    except Exception as exc:
        return json.dumps({
            "error": (
                f"SPA Workbench error: {exc}. "
                "The SPA (Space Analysis) workbench may require a material to be "
                "applied to the part, or may not be available in Student Edition."
            )
        }, indent=2)


def _com_get_product_tree(doc_name: Optional[str], max_depth: int) -> str:
    catia = _get_catia()
    doc = _doc_by_name(catia, doc_name)
    if doc.Type != "Product":
        raise ValueError(f"Product tree requires a Product document, got '{doc.Type}'.")

    def build_node(product, depth: int) -> dict:
        node = {
            "part_number": _safe_str(product, "PartNumber"),
            "name": _safe_str(product, "Name"),
            "revision": _safe_str(product, "Revision"),
            "description": _safe_str(product, "DescriptionRef"),
        }
        try:
            child_count = product.Products.Count
        except Exception:
            child_count = 0

        if depth < max_depth and child_count > 0:
            node["children"] = [
                build_node(product.Products.Item(i), depth + 1)
                for i in range(1, child_count + 1)
            ]
        else:
            node["children_count"] = child_count
        return node

    return json.dumps({
        "document": doc.Name,
        "tree": build_node(doc.Product, 0),
    }, indent=2)


def _com_update_part(doc_name: Optional[str]) -> str:
    catia = _get_catia()
    doc = _doc_by_name(catia, doc_name)
    if doc.Type != "Part":
        raise ValueError(f"Update requires a Part document, got '{doc.Type}'.")
    doc.Part.Update()
    return json.dumps({"status": "updated", "document": doc.Name}, indent=2)


def _com_fit_all_in_view() -> str:
    catia = _get_catia()
    doc = catia.ActiveDocument
    try:
        viewer = doc.GetWorkbench("CATViewer")
        viewer.Reframe()
        return json.dumps({"status": "view_reframed", "document": doc.Name}, indent=2)
    except Exception as exc:
        return json.dumps({"error": f"Could not reframe view: {exc}"}, indent=2)


def _com_get_selection_info() -> str:
    """Return info about the currently selected object(s) in CATIA."""
    catia = _get_catia()
    sel = catia.ActiveDocument.Selection
    count = sel.Count2
    items = []
    for i in range(1, count + 1):
        try:
            item = sel.Item2(i)
            obj = item.Value
            row: dict = {"index": i}
            try:
                row["name"] = obj.Name
            except Exception:
                pass
            try:
                row["type"] = obj.Type
            except Exception:
                pass
            items.append(row)
        except Exception:
            items.append({"index": i, "error": "could not read item"})
    return json.dumps({"selection_count": count, "items": items}, indent=2)


# ─── Async dispatcher ─────────────────────────────────────────────────────────

async def _run(fn, *args, **kwargs):
    """Submit fn(*args, **kwargs) to the COM thread and await the result."""
    loop = asyncio.get_event_loop()
    return await loop.run_in_executor(_com_executor, lambda: fn(*args, **kwargs))


def _err(exc: Exception) -> str:
    msg = str(exc)
    if any(k in msg for k in ("CATIA", "COM", "dispatch", "GetActiveObject")):
        return (
            f"Error: Cannot reach CATIA V5. "
            f"Ensure CATIA V5 is open and call catia_connect first. Detail: {msg}"
        )
    return f"Error: {msg}"


# ─── Input models ─────────────────────────────────────────────────────────────

class EmptyInput(BaseModel):
    model_config = ConfigDict(extra="forbid")


class DocNameInput(BaseModel):
    model_config = ConfigDict(extra="forbid")
    document_name: Optional[str] = Field(
        default=None,
        description="Document name such as 'Part1.CATPart'. Omit to use the active document.",
    )


class OpenDocInput(BaseModel):
    model_config = ConfigDict(extra="forbid")
    path: str = Field(
        ...,
        description=r"Full Windows path to the file, e.g. 'C:\\Models\\bracket.CATPart'",
    )


class SaveAsInput(BaseModel):
    model_config = ConfigDict(extra="forbid")
    path: str = Field(
        ...,
        description=r"Full output path including filename and extension, e.g. 'C:\\Out\\part_v2.CATPart'",
    )
    document_name: Optional[str] = Field(
        default=None,
        description="Document to save. Omit to use the active document.",
    )


class CloseDocInput(BaseModel):
    model_config = ConfigDict(extra="forbid")
    document_name: Optional[str] = Field(
        default=None,
        description="Document to close. Omit to use the active document.",
    )
    save: bool = Field(
        default=False,
        description="Save the document before closing if it has unsaved changes.",
    )


class ActivateDocInput(BaseModel):
    model_config = ConfigDict(extra="forbid")
    document_name: str = Field(
        ...,
        description="Exact name of the document to bring into focus, e.g. 'Part1.CATPart'",
    )


class NewPartInput(BaseModel):
    model_config = ConfigDict(extra="forbid")
    part_number: Optional[str] = Field(
        default=None,
        description="Part number / name to assign to the new part (optional)",
    )


class NewProductInput(BaseModel):
    model_config = ConfigDict(extra="forbid")
    part_number: Optional[str] = Field(
        default=None,
        description="Part number to assign to the new product assembly (optional)",
    )


class GetParametersInput(BaseModel):
    model_config = ConfigDict(extra="forbid")
    document_name: Optional[str] = Field(
        default=None,
        description="Document name. Omit to use the active document.",
    )
    filter_name: Optional[str] = Field(
        default=None,
        description="Return only parameters whose name contains this string (case-insensitive)",
    )


class SetParameterInput(BaseModel):
    model_config = ConfigDict(extra="forbid")
    parameter_name: str = Field(
        ...,
        description=(
            "Full parameter name as returned by catia_get_parameters, "
            "e.g. 'Part1\\\\Parameters\\\\Width'"
        ),
    )
    value: Any = Field(
        ...,
        description=(
            "New value in SI units: meters for lengths (50 mm → 0.05), "
            "radians for angles, kg for mass."
        ),
    )
    document_name: Optional[str] = Field(
        default=None,
        description="Document name. Omit to use the active document.",
    )


class ProductTreeInput(BaseModel):
    model_config = ConfigDict(extra="forbid")
    document_name: Optional[str] = Field(
        default=None,
        description="Product document name. Omit to use the active document.",
    )
    max_depth: int = Field(
        default=3,
        description="Maximum depth of the assembly tree to traverse (1–10).",
        ge=1,
        le=10,
    )


# ─── MCP Tools ────────────────────────────────────────────────────────────────

@mcp.tool(
    name="catia_connect",
    annotations={
        "title": "Connect to CATIA V5",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def catia_connect(params: EmptyInput) -> str:
    """Connect (or reconnect) to a running CATIA V5 instance via COM.

    Must be called before any other catia_* tool. CATIA V5 must already be
    open on this Windows machine. Works with CATIA V5-6R2020 Student Edition
    and all commercial V5 releases.

    Returns:
        str: JSON — {"status": "connected", "name": str, "documents_open": int}
             or an error string if CATIA is not running.

    Examples:
        - Always call this first when starting a CATIA session.
        - Call again if other tools return a connection error.
    """
    if not WIN32_AVAILABLE:
        return (
            "Error: pywin32 is not installed. "
            "Run: pip install pywin32   (then restart the MCP server)"
        )
    try:
        return await _run(_com_connect)
    except Exception as exc:
        return _err(exc)


@mcp.tool(
    name="catia_get_application_info",
    annotations={
        "title": "Get CATIA Application Info",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def catia_get_application_info(params: EmptyInput) -> str:
    """Get high-level information about the running CATIA V5 application.

    Returns the application name, number of open documents, window visibility,
    and the name of the currently active document.

    Returns:
        str: JSON — {name, documents_count, visible, active_document}
    """
    try:
        return await _run(_com_get_app_info)
    except Exception as exc:
        return _err(exc)


@mcp.tool(
    name="catia_list_documents",
    annotations={
        "title": "List Open CATIA Documents",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def catia_list_documents(params: EmptyInput) -> str:
    """List all documents currently open in CATIA V5.

    Returns index, name, full path, document type (Part / Product / Drawing),
    and saved status for each open document.

    Returns:
        str: JSON — {count, documents: [{index, name, full_path, type, saved}]}
    """
    try:
        return await _run(_com_list_documents)
    except Exception as exc:
        return _err(exc)


@mcp.tool(
    name="catia_open_document",
    annotations={
        "title": "Open a CATIA Document",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": False,
        "openWorldHint": False,
    },
)
async def catia_open_document(params: OpenDocInput) -> str:
    """Open a CATIA V5 file (CATPart, CATProduct, CATDrawing) from disk.

    The document becomes the active document after opening.

    Args:
        params.path: Full Windows path to the file.

    Returns:
        str: JSON — {status, name, full_path, type}
             Error if the file is not found or format is unsupported.
    """
    try:
        return await _run(_com_open_document, params.path)
    except Exception as exc:
        return _err(exc)


@mcp.tool(
    name="catia_new_part",
    annotations={
        "title": "Create New Part Document",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": False,
        "openWorldHint": False,
    },
)
async def catia_new_part(params: NewPartInput) -> str:
    """Create a new empty Part document (.CATPart) in CATIA V5.

    The new part becomes the active document.

    Args:
        params.part_number: Optional part number/name for the new part.

    Returns:
        str: JSON — {status, name, part_number}
    """
    try:
        return await _run(_com_new_part, params.part_number)
    except Exception as exc:
        return _err(exc)


@mcp.tool(
    name="catia_new_product",
    annotations={
        "title": "Create New Product Assembly",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": False,
        "openWorldHint": False,
    },
)
async def catia_new_product(params: NewProductInput) -> str:
    """Create a new empty Product assembly document (.CATProduct) in CATIA V5.

    The new product becomes the active document.

    Args:
        params.part_number: Optional part number for the new product.

    Returns:
        str: JSON — {status, name, part_number}
    """
    try:
        return await _run(_com_new_product, params.part_number)
    except Exception as exc:
        return _err(exc)


@mcp.tool(
    name="catia_save_document",
    annotations={
        "title": "Save Document",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def catia_save_document(params: DocNameInput) -> str:
    """Save a CATIA V5 document to its current path on disk.

    Args:
        params.document_name: Document to save. Uses active document if omitted.

    Returns:
        str: JSON — {status, name, path}
    """
    try:
        return await _run(_com_save_document, params.document_name)
    except Exception as exc:
        return _err(exc)


@mcp.tool(
    name="catia_save_document_as",
    annotations={
        "title": "Save Document As (new path)",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": False,
        "openWorldHint": False,
    },
)
async def catia_save_document_as(params: SaveAsInput) -> str:
    """Save a CATIA V5 document to a new path / filename.

    The file extension controls the format:
      .CATPart, .CATProduct, .CATDrawing — native CATIA formats
      .stp / .step — STEP (exchange format)
      .igs / .iges — IGES
      .stl          — STL mesh

    Args:
        params.path: Full output path including filename and extension.
        params.document_name: Document to save. Uses active document if omitted.

    Returns:
        str: JSON — {status, name, path}
    """
    try:
        return await _run(_com_save_document_as, params.path, params.document_name)
    except Exception as exc:
        return _err(exc)


@mcp.tool(
    name="catia_close_document",
    annotations={
        "title": "Close Document",
        "readOnlyHint": False,
        "destructiveHint": True,
        "idempotentHint": False,
        "openWorldHint": False,
    },
)
async def catia_close_document(params: CloseDocInput) -> str:
    """Close a CATIA V5 document.

    Unsaved changes are discarded unless save=True is passed.

    Args:
        params.document_name: Document to close. Uses active document if omitted.
        params.save: Save before closing if there are unsaved changes (default False).

    Returns:
        str: JSON — {status, name}
    """
    try:
        return await _run(_com_close_document, params.document_name, params.save)
    except Exception as exc:
        return _err(exc)


@mcp.tool(
    name="catia_activate_document",
    annotations={
        "title": "Activate Document",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def catia_activate_document(params: ActivateDocInput) -> str:
    """Bring a specific open document into focus as the active document.

    Use catia_list_documents to find exact document names.

    Args:
        params.document_name: Exact name of the document to activate.

    Returns:
        str: JSON — {status, name}
    """
    try:
        return await _run(_com_activate_document, params.document_name)
    except Exception as exc:
        return _err(exc)


@mcp.tool(
    name="catia_get_part_info",
    annotations={
        "title": "Get Part Information",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def catia_get_part_info(params: DocNameInput) -> str:
    """Get detailed information about a CATIA V5 Part document.

    Returns part number, revision, description, nomenclature, the list of
    bodies, and the count of user parameters. Only works on .CATPart documents.

    Args:
        params.document_name: Part document name. Uses active document if omitted.

    Returns:
        str: JSON — {document, part_number, revision, description, nomenclature,
                     bodies_count, bodies: [{index, name}], parameters_count}
             Error if the document is not a Part type.
    """
    try:
        return await _run(_com_get_part_info, params.document_name)
    except Exception as exc:
        return _err(exc)


@mcp.tool(
    name="catia_get_parameters",
    annotations={
        "title": "List Document Parameters",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def catia_get_parameters(params: GetParametersInput) -> str:
    """List all parameters in a CATIA V5 Part or Product document.

    Returns each parameter's full name, current value, and value type.
    Parameters include user-defined values, formulas, and design table references.

    Args:
        params.document_name: Document name. Uses active document if omitted.
        params.filter_name: Only return parameters whose name contains this string.

    Returns:
        str: JSON — {document, total_parameters, count,
                     parameters: [{index, name, value, value_type}]}
    """
    try:
        return await _run(_com_get_parameters, params.document_name, params.filter_name)
    except Exception as exc:
        return _err(exc)


@mcp.tool(
    name="catia_set_parameter",
    annotations={
        "title": "Set Parameter Value",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": False,
        "openWorldHint": False,
    },
)
async def catia_set_parameter(params: SetParameterInput) -> str:
    """Set the value of a parameter in a CATIA V5 Part or Product.

    IMPORTANT — use SI units:
      • Lengths: meters  (e.g. 50 mm → value=0.05)
      • Angles:  radians (e.g. 45° → value=0.7854)
      • Mass:    kilograms

    After setting the value the part is updated automatically.
    Use catia_get_parameters first to find the exact parameter name.

    Args:
        params.parameter_name: Full name as shown by catia_get_parameters.
        params.value: New value in SI units.
        params.document_name: Document name. Uses active document if omitted.

    Returns:
        str: JSON — {status, parameter, old_value, new_value}
             Error if the parameter is not found or the value is out of range.
    """
    try:
        return await _run(_com_set_parameter, params.parameter_name, params.value, params.document_name)
    except Exception as exc:
        return _err(exc)


@mcp.tool(
    name="catia_get_mass_properties",
    annotations={
        "title": "Get Mass Properties (SPA)",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def catia_get_mass_properties(params: DocNameInput) -> str:
    """Compute mass, volume, area, density, and centre of gravity of a Part.

    Uses CATIA's SPA (Space Analysis) workbench. For accurate mass the part
    must have a material applied; otherwise CATIA uses a default density.
    Only works on .CATPart documents.

    Args:
        params.document_name: Part document name. Uses active document if omitted.

    Returns:
        str: JSON — {document, mass_kg, volume_m3, volume_cm3,
                     wet_area_m2, density_kg_m3,
                     gravity_center_m: {x, y, z}}
             Error message if SPA is not available (e.g. no material assigned).
    """
    try:
        return await _run(_com_get_mass_properties, params.document_name)
    except Exception as exc:
        return _err(exc)


@mcp.tool(
    name="catia_get_product_tree",
    annotations={
        "title": "Get Product Assembly Tree",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def catia_get_product_tree(params: ProductTreeInput) -> str:
    """Return the hierarchical assembly structure of a Product document.

    Traverses the assembly tree and returns part numbers, names, revisions,
    and descriptions for all components up to max_depth levels deep.
    Only works on .CATProduct documents.

    Args:
        params.document_name: Product document name. Uses active document if omitted.
        params.max_depth: Depth to traverse (1–10, default 3).

    Returns:
        str: JSON — {document, tree: {part_number, name, revision, description,
                     children: [...] | children_count}}
    """
    try:
        return await _run(_com_get_product_tree, params.document_name, params.max_depth)
    except Exception as exc:
        return _err(exc)


@mcp.tool(
    name="catia_update_part",
    annotations={
        "title": "Update Part Geometry",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def catia_update_part(params: DocNameInput) -> str:
    """Force CATIA V5 to recompute all features in a Part document.

    Call this after modifying parameters if you want to ensure the geometry
    is fully updated before querying mass properties or taking measurements.

    Args:
        params.document_name: Part document name. Uses active document if omitted.

    Returns:
        str: JSON — {status, document}
    """
    try:
        return await _run(_com_update_part, params.document_name)
    except Exception as exc:
        return _err(exc)


@mcp.tool(
    name="catia_fit_all_in_view",
    annotations={
        "title": "Fit All In View (zoom to fit)",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def catia_fit_all_in_view(params: EmptyInput) -> str:
    """Zoom the CATIA 3D viewer so all geometry fits in the viewport.

    Equivalent to pressing Ctrl+F or using View > Fit All In in CATIA.

    Returns:
        str: JSON — {status, document}  or an error if the viewer is unavailable.
    """
    try:
        return await _run(_com_fit_all_in_view)
    except Exception as exc:
        return _err(exc)


@mcp.tool(
    name="catia_get_selection",
    annotations={
        "title": "Get Current Selection",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def catia_get_selection(params: EmptyInput) -> str:
    """Return the objects currently selected in the CATIA V5 viewport.

    Useful for identifying what the user has clicked on (bodies, faces,
    features, products, etc.) before performing an operation on them.

    Returns:
        str: JSON — {selection_count, items: [{index, name, type}]}
    """
    try:
        return await _run(_com_get_selection_info)
    except Exception as exc:
        return _err(exc)


# ─── Entry point ──────────────────────────────────────────────────────────────

if __name__ == "__main__":
    if not WIN32_AVAILABLE:
        print(
            "ERROR: pywin32 is not installed.\n"
            "Install it with:  pip install pywin32",
            file=sys.stderr,
        )
        sys.exit(1)
    mcp.run()  # stdio transport (default) — correct for Claude Desktop
