"""
Tableau Local Workbook MCP Server
=================================
A custom MCP server for reading and modifying Tableau Workbook (.twb/.twbx) files locally.
Designed for use with Claude Desktop via stdio transport.

Tools (Workbook Structure — Read):
  - tableau_read_workbook_structure: Parse and display workbook structure
  - tableau_list_fields: List all fields/columns in a datasource
  - tableau_list_calculated_fields: List all calculated fields with formulas
  - tableau_list_parameters: List all parameters in a workbook
  - tableau_list_sets: List all sets in a datasource

Tools (Workbook Structure — Write):
  - tableau_add_calculated_field: Add a new calculated field to a datasource
  - tableau_remove_calculated_field: Remove a calculated field from a datasource
  - tableau_add_parameter: Add a new parameter (range, list, or all-value)
  - tableau_remove_parameter: Remove a parameter
  - tableau_modify_parameter: Modify a parameter's value, range, or allowed values
  - tableau_add_set: Add a manual or Top N set
  - tableau_remove_set: Remove a set
  - tableau_add_group: Create custom groups (combine dimension values)
  - tableau_add_bin: Create bin fields (numeric ranges)
  - tableau_format_field: Set number/date format on a field
  - tableau_add_alias: Add display aliases to a field's values
  - tableau_organize_folders: Create/update field folders
  - tableau_add_datasource_filter: Add pre-filters at datasource level
  - tableau_modify_connection: Change datasource connection details
  - tableau_save_workbook: Save the modified workbook (creates backup first)

Tools (Data Query via Hyper API):
  - tableau_list_hyper_tables: List all tables in a .hyper extract file
  - tableau_describe_hyper_table: Show column names, types, and row count for a table
  - tableau_query_hyper: Run SQL queries against .hyper extract data
"""

import json
import os
import re
import shutil
import zipfile
import tempfile
from datetime import datetime
from typing import Optional, List
from lxml import etree
from pydantic import BaseModel, Field, ConfigDict, field_validator
from mcp.server.fastmcp import FastMCP
from tableauhyperapi import HyperProcess, Telemetry, Connection, TableName, SqlType

# =============================================================================
# Server Setup
# =============================================================================

mcp = FastMCP("tableau_local_mcp")

# =============================================================================
# Input Models (Pydantic v2)
# =============================================================================

class ReadWorkbookInput(BaseModel):
    """Input for reading workbook structure."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(
        ...,
        description="Absolute path to a .twb or .twbx file (e.g., '/Users/you/Documents/My Tableau Repository/Workbooks/Superstore.twb')",
        min_length=1,
    )

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v


class DatasourceSelector(BaseModel):
    """Input that requires selecting a datasource within a workbook."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(
        ...,
        description="Absolute path to a .twb or .twbx file",
        min_length=1,
    )
    datasource_name: Optional[str] = Field(
        default=None,
        description="Name of the datasource to target. If omitted and there is only one datasource, it will be used automatically. Otherwise lists available datasources.",
    )

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v


class AddCalculatedFieldInput(BaseModel):
    """Input for adding a calculated field."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    datasource_name: Optional[str] = Field(
        default=None,
        description="Datasource name. If omitted and only one datasource exists, it is used automatically.",
    )
    field_name: str = Field(
        ...,
        description="Display name for the new calculated field (e.g., 'Profit Margin')",
        min_length=1,
        max_length=200,
    )
    formula: str = Field(
        ...,
        description="Tableau calculation formula (e.g., '[Profit] / [Sales]')",
        min_length=1,
    )
    datatype: str = Field(
        default="real",
        description="Data type: 'string', 'integer', 'real', 'boolean', 'date', 'datetime'",
    )

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v

    @field_validator("datatype")
    @classmethod
    def validate_datatype(cls, v: str) -> str:
        allowed = {"string", "integer", "real", "boolean", "date", "datetime"}
        if v not in allowed:
            raise ValueError(f"datatype must be one of: {', '.join(sorted(allowed))}")
        return v


class RemoveCalculatedFieldInput(BaseModel):
    """Input for removing a calculated field."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    datasource_name: Optional[str] = Field(default=None, description="Datasource name (auto-selected if only one)")
    field_name: str = Field(..., description="Name of the calculated field to remove", min_length=1)

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v


class ModifyConnectionInput(BaseModel):
    """Input for modifying a datasource connection."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    datasource_name: Optional[str] = Field(default=None, description="Datasource name (auto-selected if only one)")
    server: Optional[str] = Field(default=None, description="New server hostname/IP")
    port: Optional[str] = Field(default=None, description="New port number")
    dbname: Optional[str] = Field(default=None, description="New database name")
    username: Optional[str] = Field(default=None, description="New username")
    filename: Optional[str] = Field(default=None, description="New file path (for file-based connections like Excel, CSV)")

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v


class SaveWorkbookInput(BaseModel):
    """Input for saving a modified workbook."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to the .twb file to save", min_length=1)
    output_path: Optional[str] = Field(
        default=None,
        description="Optional output path. If omitted, overwrites the original (after creating a backup).",
    )
    create_backup: bool = Field(default=True, description="Whether to create a .bak backup before overwriting")

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v


class HyperFileInput(BaseModel):
    """Input for Hyper file operations."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(
        ...,
        description=(
            "Path to a .hyper file directly, OR a .twbx file (the .hyper inside will be found automatically). "
            "Example: '/Users/you/Documents/My Tableau Repository/Workbooks/Superstore.twbx'"
        ),
        min_length=1,
    )

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".hyper", ".twbx")):
            raise ValueError("File must be a .hyper or .twbx file")
        return v


class HyperTableInput(BaseModel):
    """Input for describing a specific table in a Hyper file."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Path to a .hyper or .twbx file", min_length=1)
    table_name: Optional[str] = Field(
        default=None,
        description="Table name to describe. If omitted and only one table exists, it is used automatically.",
    )
    schema_name: Optional[str] = Field(
        default="Extract",
        description="Schema name (default: 'Extract', which is Tableau's default schema for extracts).",
    )

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".hyper", ".twbx")):
            raise ValueError("File must be a .hyper or .twbx file")
        return v


class HyperQueryInput(BaseModel):
    """Input for querying data from a Hyper extract."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Path to a .hyper or .twbx file", min_length=1)
    sql: str = Field(
        ...,
        description=(
            'SQL query to execute against the Hyper file. '
            'Use double-quoted identifiers for table/column names. '
            'Example: SELECT "Category", SUM("Sales") FROM "Extract"."Extract" GROUP BY "Category" ORDER BY SUM("Sales") DESC'
        ),
        min_length=1,
    )
    limit: int = Field(
        default=100,
        description="Maximum number of rows to return (safety limit to avoid huge outputs). Default 100, max 10000.",
        ge=1,
        le=10000,
    )

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".hyper", ".twbx")):
            raise ValueError("File must be a .hyper or .twbx file")
        return v


# --- Tier 1: Parameters & Sets ---

class AddParameterInput(BaseModel):
    """Input for adding a parameter to a workbook."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    param_name: str = Field(..., description="Display name for the parameter (e.g., 'Discount Threshold')", min_length=1, max_length=200)
    datatype: str = Field(default="real", description="Data type: 'string', 'integer', 'real', 'date'")
    current_value: str = Field(..., description="Default/current value for the parameter (e.g., '0.2', '100', '\"West\"' for strings)")
    domain_type: str = Field(default="range", description="'range' for min/max slider, 'list' for dropdown, 'all' for any value")
    min_value: Optional[str] = Field(default=None, description="Minimum value (for range domain)")
    max_value: Optional[str] = Field(default=None, description="Maximum value (for range domain)")
    step_size: Optional[str] = Field(default=None, description="Step/granularity (for range domain, e.g., '0.05', '1')")
    allowed_values: Optional[List[str]] = Field(default=None, description="List of allowed values (for list domain, e.g., ['East', 'West', 'Central'])")

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v

    @field_validator("datatype")
    @classmethod
    def validate_datatype(cls, v: str) -> str:
        allowed = {"string", "integer", "real", "date"}
        if v not in allowed:
            raise ValueError(f"datatype must be one of: {', '.join(sorted(allowed))}")
        return v

    @field_validator("domain_type")
    @classmethod
    def validate_domain_type(cls, v: str) -> str:
        allowed = {"range", "list", "all"}
        if v not in allowed:
            raise ValueError(f"domain_type must be one of: {', '.join(sorted(allowed))}")
        return v


class RemoveParameterInput(BaseModel):
    """Input for removing a parameter from a workbook."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    param_name: str = Field(..., description="Name of the parameter to remove", min_length=1)

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v


class ModifyParameterInput(BaseModel):
    """Input for modifying an existing parameter."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    param_name: str = Field(..., description="Name of the parameter to modify", min_length=1)
    new_value: Optional[str] = Field(default=None, description="New current/default value")
    new_min: Optional[str] = Field(default=None, description="New minimum value (range parameters)")
    new_max: Optional[str] = Field(default=None, description="New maximum value (range parameters)")
    new_step: Optional[str] = Field(default=None, description="New step size (range parameters)")
    new_allowed_values: Optional[List[str]] = Field(default=None, description="New list of allowed values (list parameters)")

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v


class AddSetInput(BaseModel):
    """Input for adding a set to a datasource."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    datasource_name: Optional[str] = Field(default=None, description="Datasource name (auto-selected if only one)")
    set_name: str = Field(..., description="Display name for the set (e.g., 'Top Customers')", min_length=1, max_length=200)
    field_name: str = Field(..., description="The dimension field to base the set on (e.g., 'State/Province', 'Customer Name')")
    members: Optional[List[str]] = Field(default=None, description="Explicit list of members for a manual set (e.g., ['California', 'New York'])")
    top_n: Optional[int] = Field(default=None, description="Number of top/bottom records (for Top N sets)", ge=1)
    top_direction: str = Field(default="top", description="'top' or 'bottom' (for Top N sets)")
    top_by_field: Optional[str] = Field(default=None, description="Measure field to rank by (for Top N sets, e.g., 'Sales')")

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v


class RemoveSetInput(BaseModel):
    """Input for removing a set from a datasource."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    datasource_name: Optional[str] = Field(default=None, description="Datasource name (auto-selected if only one)")
    set_name: str = Field(..., description="Name of the set to remove", min_length=1)

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v


# --- Tier 2: Groups, Bins, Formatting, Aliases, Folders, Filters ---

class AddGroupInput(BaseModel):
    """Input for adding a custom group to a datasource."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    datasource_name: Optional[str] = Field(default=None, description="Datasource name (auto-selected if only one)")
    group_name: str = Field(..., description="Display name for the group (e.g., 'Region Groups')", min_length=1, max_length=200)
    field_name: str = Field(..., description="The dimension field to group (e.g., 'State/Province')")
    groups: dict = Field(..., description="Mapping of group label to list of members. Example: {'Northeast': ['New York', 'Massachusetts'], 'West Coast': ['California', 'Oregon']}")

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v


class AddBinInput(BaseModel):
    """Input for adding a bin field to a datasource."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    datasource_name: Optional[str] = Field(default=None, description="Datasource name (auto-selected if only one)")
    field_name: str = Field(..., description="The numeric measure field to bin (e.g., 'Sales')")
    bin_size: float = Field(..., description="Size of each bin (e.g., 1000 for $0-$1K, $1K-$2K, etc.)", gt=0)
    bin_name: Optional[str] = Field(default=None, description="Custom display name (defaults to 'FieldName (bin)')")

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v


class FormatFieldInput(BaseModel):
    """Input for setting number/date format on a field."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    datasource_name: Optional[str] = Field(default=None, description="Datasource name (auto-selected if only one)")
    field_name: str = Field(..., description="The field to format (e.g., 'Sales', 'Profit Ratio')")
    format_string: str = Field(..., description="Tableau format string (e.g., '$#,##0', '0.0%', 'MM/DD/YYYY', '#,##0.00')", min_length=1)

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v


class AddAliasInput(BaseModel):
    """Input for adding aliases (renaming field values) to a field."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    datasource_name: Optional[str] = Field(default=None, description="Datasource name (auto-selected if only one)")
    field_name: str = Field(..., description="The dimension field to add aliases to (e.g., 'Ship Mode')")
    aliases: dict = Field(..., description="Mapping of original value to alias. Example: {'Standard Class': 'Standard', 'First Class': 'Express'}")

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v


class OrganizeFoldersInput(BaseModel):
    """Input for creating/managing field folders in a datasource."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    datasource_name: Optional[str] = Field(default=None, description="Datasource name (auto-selected if only one)")
    folder_name: str = Field(..., description="Name of the folder to create or update", min_length=1)
    role: str = Field(default="dimensions", description="'dimensions' or 'measures'")
    field_names: List[str] = Field(..., description="List of field names to include in this folder")

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v

    @field_validator("role")
    @classmethod
    def validate_role(cls, v: str) -> str:
        if v not in ("dimensions", "measures"):
            raise ValueError("role must be 'dimensions' or 'measures'")
        return v


class AddDatasourceFilterInput(BaseModel):
    """Input for adding a datasource-level filter."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    datasource_name: Optional[str] = Field(default=None, description="Datasource name (auto-selected if only one)")
    field_name: str = Field(..., description="The field to filter on (e.g., 'Region', 'Order Date')")
    include_values: Optional[List[str]] = Field(default=None, description="Values to include (for categorical filters)")
    exclude_values: Optional[List[str]] = Field(default=None, description="Values to exclude (for categorical filters)")
    min_value: Optional[str] = Field(default=None, description="Minimum value (for range/date filters)")
    max_value: Optional[str] = Field(default=None, description="Maximum value (for range/date filters)")

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v


# In-memory cache of parsed workbooks for multi-step editing workflows
_workbook_cache: dict[str, etree._ElementTree] = {}

# Cache for extracted .hyper file paths from .twbx files
_hyper_extract_cache: dict[str, str] = {}

# Writable temp directory for Hyper engine logs
_hyper_log_dir: Optional[str] = None


def _get_hyper_process() -> HyperProcess:
    """
    Create a HyperProcess with a writable log directory.
    The Hyper engine needs to write log files, so we point it to a temp dir.
    """
    global _hyper_log_dir
    if _hyper_log_dir is None or not os.path.exists(_hyper_log_dir):
        _hyper_log_dir = tempfile.mkdtemp(prefix="hyper_logs_")
    return HyperProcess(
        telemetry=Telemetry.DO_NOT_SEND_USAGE_DATA_TO_TABLEAU,
        parameters={"log_dir": _hyper_log_dir},
    )


def _resolve_hyper_path(filepath: str) -> str:
    """
    Resolve a .hyper or .twbx path to the actual .hyper file path.
    For .twbx files, extracts the .hyper file to a temp directory (cached).
    """
    filepath = os.path.expanduser(filepath)
    if not os.path.exists(filepath):
        raise FileNotFoundError(f"File not found: {filepath}")

    if filepath.endswith(".hyper"):
        return filepath

    # .twbx — extract the .hyper file
    if filepath in _hyper_extract_cache:
        cached = _hyper_extract_cache[filepath]
        if os.path.exists(cached):
            return cached

    with zipfile.ZipFile(filepath, "r") as z:
        hyper_names = [n for n in z.namelist() if n.endswith(".hyper")]
        if not hyper_names:
            raise ValueError(
                f"No .hyper extract found inside '{os.path.basename(filepath)}'. "
                f"This workbook may use a live connection instead of an extract. "
                f"Contents: {', '.join(z.namelist()[:10])}"
            )
        tmpdir = tempfile.mkdtemp(prefix="tableau_hyper_")
        z.extract(hyper_names[0], tmpdir)
        hyper_path = os.path.join(tmpdir, hyper_names[0])
        _hyper_extract_cache[filepath] = hyper_path
        return hyper_path


def _resolve_twb_path(filepath: str) -> tuple[str, Optional[str]]:
    """
    Resolve a .twb or .twbx path to the actual XML file path.
    For .twbx files, extracts the .twb XML to a temp directory.
    Returns (twb_path, twbx_original_path_or_none).
    """
    filepath = os.path.expanduser(filepath)
    if not os.path.exists(filepath):
        raise FileNotFoundError(f"File not found: {filepath}")

    if filepath.endswith(".twbx"):
        # Extract the .twb from inside the .twbx zip
        tmpdir = tempfile.mkdtemp(prefix="tableau_mcp_")
        with zipfile.ZipFile(filepath, "r") as z:
            twb_names = [n for n in z.namelist() if n.endswith(".twb")]
            if not twb_names:
                raise ValueError(f"No .twb file found inside {filepath}")
            z.extract(twb_names[0], tmpdir)
            return os.path.join(tmpdir, twb_names[0]), filepath
    return filepath, None


def _parse_workbook(filepath: str) -> etree._ElementTree:
    """Parse a TWB file, using cache if available."""
    filepath = os.path.expanduser(filepath)
    if filepath in _workbook_cache:
        return _workbook_cache[filepath]

    twb_path, _ = _resolve_twb_path(filepath)
    parser = etree.XMLParser(remove_blank_text=False, strip_cdata=False)
    tree = etree.parse(twb_path, parser)
    _workbook_cache[filepath] = tree
    return tree


def _find_datasource(tree: etree._ElementTree, datasource_name: Optional[str]) -> tuple[etree._Element, str]:
    """
    Find a datasource element by name. If name is None and there's exactly
    one non-Parameters datasource, return it automatically.
    Returns (datasource_element, datasource_caption_or_name).
    """
    root = tree.getroot()
    all_ds = root.findall(".//datasource")
    # Filter out the internal "Parameters" datasource
    real_ds = [ds for ds in all_ds if ds.get("name", "") != "Parameters" and ds.get("caption", ds.get("name", "")) != "Parameters"]

    if not real_ds:
        raise ValueError("No datasources found in this workbook.")

    if datasource_name is None:
        if len(real_ds) == 1:
            ds = real_ds[0]
            return ds, ds.get("caption", ds.get("name", "unknown"))
        names = [ds.get("caption", ds.get("name", "?")) for ds in real_ds]
        raise ValueError(
            f"Multiple datasources found. Please specify datasource_name. "
            f"Available: {', '.join(names)}"
        )

    # Search by caption first, then by internal name
    for ds in real_ds:
        caption = ds.get("caption", "")
        name = ds.get("name", "")
        if datasource_name.lower() in (caption.lower(), name.lower()):
            return ds, caption or name

    names = [ds.get("caption", ds.get("name", "?")) for ds in real_ds]
    raise ValueError(
        f"Datasource '{datasource_name}' not found. "
        f"Available: {', '.join(names)}"
    )


def _sanitize_field_name(name: str) -> str:
    """Convert a display name to a Tableau internal column name like [Calculation_XXX]."""
    safe = re.sub(r"[^a-zA-Z0-9_]", "_", name)
    return f"[Calculation_{safe}]"


# Tableau DTD element order for a datasource
_DS_ELEMENT_ORDER = [
    "repository-location", "connection", "utility-dimensions", "dimension",
    "overridable-settings", "aliases", "column", "column-instance", "group",
    "mapped-images", "drill-paths", "unlinked-server-hierarchies",
    "folders-common", "folders-parameters", "actions", "calculated-members",
    "extract", "layout", "style", "semantic-values", "date-options",
    "default-date-format", "default-sorts", "field-sort-info",
    "datasource-dependencies", "explainability", "filter", "object-graph",
]


def _insert_in_ds_order(ds: etree._Element, tag: str) -> etree._Element:
    """Create and insert a child element into a datasource at the correct DTD position.

    Tableau's XML schema requires elements in a strict order. This function
    finds the right insertion point by checking what elements already exist
    and placing the new element after the last element of the same or earlier type.

    Returns the newly created element (already inserted into ds).
    """
    # Find the index of this tag in the order
    try:
        tag_idx = _DS_ELEMENT_ORDER.index(tag)
    except ValueError:
        # Unknown tag — append at end
        elem = etree.SubElement(ds, tag)
        return elem

    # Find the correct insertion position:
    # After the last child whose tag is at the same or earlier position in the order
    insert_pos = 0
    for i, child in enumerate(ds):
        child_tag = child.tag
        try:
            child_idx = _DS_ELEMENT_ORDER.index(child_tag)
        except ValueError:
            continue
        if child_idx <= tag_idx:
            insert_pos = i + 1

    elem = etree.Element(tag)
    ds.insert(insert_pos, elem)
    return elem


# =============================================================================
# Tools
# =============================================================================

@mcp.tool(
    name="tableau_read_workbook_structure",
    annotations={
        "title": "Read Tableau Workbook Structure",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_read_workbook_structure(params: ReadWorkbookInput) -> str:
    """Parse and display the full structure of a Tableau Workbook (.twb or .twbx) file.

    Returns workbook version, list of datasources with their connection types,
    all worksheets, dashboards, and a summary of calculated fields and parameters.

    Args:
        params (ReadWorkbookInput): Contains filepath to the .twb or .twbx file.

    Returns:
        str: Markdown-formatted summary of the workbook structure.
    """
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        version = root.get("version", "unknown")
        lines = [f"# Workbook Structure\n**File:** `{os.path.basename(params.filepath)}`\n**Tableau Version:** {version}\n"]

        # --- Datasources ---
        datasources = root.findall(".//datasource")
        lines.append(f"## Datasources ({len(datasources)})\n")
        for ds in datasources:
            caption = ds.get("caption", ds.get("name", "unnamed"))
            ds_name = ds.get("name", "")
            inline = ds.get("inline", "")
            conn = ds.find(".//connection")
            conn_class = conn.get("class", "unknown") if conn is not None else "N/A"
            conn_server = conn.get("server", "") if conn is not None else ""
            conn_dbname = conn.get("dbname", "") if conn is not None else ""
            conn_filename = conn.get("filename", "") if conn is not None else ""

            lines.append(f"- **{caption}** (internal: `{ds_name}`)")
            lines.append(f"  - Connection: `{conn_class}`")
            if conn_server:
                lines.append(f"  - Server: `{conn_server}`")
            if conn_dbname:
                lines.append(f"  - Database: `{conn_dbname}`")
            if conn_filename:
                lines.append(f"  - File: `{conn_filename}`")

            # Count calculated fields
            calcs = ds.findall(".//column[@calculation]")
            if calcs:
                lines.append(f"  - Calculated fields: {len(calcs)}")

        # --- Worksheets ---
        worksheets = root.findall(".//worksheet")
        lines.append(f"\n## Worksheets ({len(worksheets)})\n")
        for ws in worksheets:
            lines.append(f"- {ws.get('name', 'unnamed')}")

        # --- Dashboards ---
        dashboards = root.findall(".//dashboard")
        if dashboards:
            lines.append(f"\n## Dashboards ({len(dashboards)})\n")
            for db in dashboards:
                lines.append(f"- {db.get('name', 'unnamed')}")

        # --- Parameters ---
        params_ds = root.find(".//datasource[@name='Parameters']")
        if params_ds is not None:
            param_cols = params_ds.findall(".//column")
            if param_cols:
                lines.append(f"\n## Parameters ({len(param_cols)})\n")
                for col in param_cols:
                    pname = col.get("caption", col.get("name", "?"))
                    ptype = col.get("datatype", "?")
                    lines.append(f"- **{pname}** (type: {ptype})")

        return "\n".join(lines)

    except Exception as e:
        return f"Error reading workbook: {type(e).__name__}: {e}"


@mcp.tool(
    name="tableau_list_fields",
    annotations={
        "title": "List Fields in a Datasource",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_list_fields(params: DatasourceSelector) -> str:
    """List all fields (columns) in a specific datasource of a Tableau workbook.

    Shows field name, data type, role (dimension/measure), and whether it is a calculated field.

    Args:
        params (DatasourceSelector): Contains filepath and optional datasource_name.

    Returns:
        str: Markdown-formatted table of all fields.
    """
    try:
        tree = _parse_workbook(params.filepath)
        ds, ds_caption = _find_datasource(tree, params.datasource_name)

        columns = ds.findall(".//column")
        if not columns:
            return f"No columns found in datasource '{ds_caption}'."

        lines = [f"# Fields in '{ds_caption}'\n"]
        lines.append("| # | Name | Data Type | Role | Calculated |")
        lines.append("|---|------|-----------|------|------------|")

        for i, col in enumerate(columns, 1):
            name = col.get("caption", col.get("name", "?"))
            dtype = col.get("datatype", "?")
            role = col.get("role", "?")
            has_calc = "Yes" if col.get("calculation") is not None or col.find("calculation") is not None else "No"
            lines.append(f"| {i} | {name} | {dtype} | {role} | {has_calc} |")

        lines.append(f"\n**Total fields:** {len(columns)}")
        return "\n".join(lines)

    except Exception as e:
        return f"Error listing fields: {type(e).__name__}: {e}"


@mcp.tool(
    name="tableau_list_calculated_fields",
    annotations={
        "title": "List Calculated Fields with Formulas",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_list_calculated_fields(params: DatasourceSelector) -> str:
    """List all calculated fields and their formulas in a datasource.

    Args:
        params (DatasourceSelector): Contains filepath and optional datasource_name.

    Returns:
        str: Markdown list of calculated fields with their Tableau formulas.
    """
    try:
        tree = _parse_workbook(params.filepath)
        ds, ds_caption = _find_datasource(tree, params.datasource_name)

        calcs = []
        for col in ds.findall(".//column"):
            calc_elem = col.find("calculation")
            calc_attr = col.get("calculation")
            if calc_elem is not None or calc_attr:
                name = col.get("caption", col.get("name", "?"))
                formula = ""
                if calc_elem is not None:
                    formula = calc_elem.get("formula", calc_elem.text or "")
                elif calc_attr:
                    formula = calc_attr
                dtype = col.get("datatype", "?")
                calcs.append((name, dtype, formula.strip()))

        if not calcs:
            return f"No calculated fields found in datasource '{ds_caption}'."

        lines = [f"# Calculated Fields in '{ds_caption}'\n"]
        for name, dtype, formula in calcs:
            lines.append(f"### {name}")
            lines.append(f"- **Type:** {dtype}")
            lines.append(f"- **Formula:** `{formula}`\n")

        lines.append(f"**Total calculated fields:** {len(calcs)}")
        return "\n".join(lines)

    except Exception as e:
        return f"Error listing calculated fields: {type(e).__name__}: {e}"


@mcp.tool(
    name="tableau_add_calculated_field",
    annotations={
        "title": "Add a Calculated Field",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": False,
        "openWorldHint": False,
    },
)
async def tableau_add_calculated_field(params: AddCalculatedFieldInput) -> str:
    """Add a new calculated field to a datasource in a Tableau workbook.

    The field is injected into the TWB XML as a <column> element with a nested
    <calculation> element. You must call tableau_save_workbook afterwards to
    persist the change to disk.

    Args:
        params (AddCalculatedFieldInput): Contains filepath, datasource_name,
            field_name, formula, and datatype.

    Returns:
        str: Confirmation message with the field details, or error description.
    """
    try:
        tree = _parse_workbook(params.filepath)
        ds, ds_caption = _find_datasource(tree, params.datasource_name)

        # Check for duplicate names
        for col in ds.findall(".//column"):
            existing_name = col.get("caption", col.get("name", ""))
            if existing_name.lower() == params.field_name.lower():
                return (
                    f"Error: A field named '{params.field_name}' already exists in "
                    f"datasource '{ds_caption}'. Use a different name or remove the "
                    f"existing field first with tableau_remove_calculated_field."
                )

        # Build the internal name
        internal_name = _sanitize_field_name(params.field_name)

        # Create the <column> element
        col_elem = etree.SubElement(ds, "column")
        col_elem.set("caption", params.field_name)
        col_elem.set("datatype", params.datatype)
        col_elem.set("name", internal_name)
        col_elem.set("role", "measure" if params.datatype in ("integer", "real") else "dimension")
        col_elem.set("type", "quantitative" if params.datatype in ("integer", "real") else "nominal")

        # Create the nested <calculation> element
        calc_elem = etree.SubElement(col_elem, "calculation")
        calc_elem.set("class", "tableau")
        calc_elem.set("formula", params.formula)

        # Update cache
        _workbook_cache[os.path.expanduser(params.filepath)] = tree

        return (
            f"Successfully added calculated field to datasource '{ds_caption}':\n\n"
            f"- **Name:** {params.field_name}\n"
            f"- **Internal:** `{internal_name}`\n"
            f"- **Formula:** `{params.formula}`\n"
            f"- **Type:** {params.datatype}\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist this change to disk."
        )

    except Exception as e:
        return f"Error adding calculated field: {type(e).__name__}: {e}"


@mcp.tool(
    name="tableau_remove_calculated_field",
    annotations={
        "title": "Remove a Calculated Field",
        "readOnlyHint": False,
        "destructiveHint": True,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_remove_calculated_field(params: RemoveCalculatedFieldInput) -> str:
    """Remove a calculated field from a datasource.

    Only calculated fields (those with a <calculation> element) can be removed.
    Native database columns cannot be removed. Call tableau_save_workbook
    afterwards to persist.

    Args:
        params (RemoveCalculatedFieldInput): Contains filepath, datasource_name, field_name.

    Returns:
        str: Confirmation or error message.
    """
    try:
        tree = _parse_workbook(params.filepath)
        ds, ds_caption = _find_datasource(tree, params.datasource_name)

        for col in ds.findall(".//column"):
            name = col.get("caption", col.get("name", ""))
            if name.lower() == params.field_name.lower():
                if col.find("calculation") is None and col.get("calculation") is None:
                    return f"Error: '{params.field_name}' is not a calculated field and cannot be removed."
                ds.remove(col)
                _workbook_cache[os.path.expanduser(params.filepath)] = tree
                return (
                    f"Removed calculated field '{params.field_name}' from '{ds_caption}'.\n\n"
                    f"**Important:** Call `tableau_save_workbook` to persist this change."
                )

        return f"Error: Field '{params.field_name}' not found in datasource '{ds_caption}'."

    except Exception as e:
        return f"Error removing field: {type(e).__name__}: {e}"


@mcp.tool(
    name="tableau_list_parameters",
    annotations={
        "title": "List Workbook Parameters",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_list_parameters(params: ReadWorkbookInput) -> str:
    """List all parameters defined in a Tableau workbook with their values and types.

    Args:
        params (ReadWorkbookInput): Contains filepath to the workbook.

    Returns:
        str: Markdown-formatted list of parameters.
    """
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        params_ds = root.find(".//datasource[@name='Parameters']")
        if params_ds is None:
            return "No parameters found in this workbook."

        columns = params_ds.findall(".//column")
        if not columns:
            return "Parameters datasource exists but contains no parameters."

        lines = ["# Workbook Parameters\n"]
        for col in columns:
            name = col.get("caption", col.get("name", "?"))
            dtype = col.get("datatype", "?")
            value = col.get("value", "N/A")
            param_domain = col.get("param-domain-type", "")
            lines.append(f"### {name}")
            lines.append(f"- **Type:** {dtype}")
            if value != "N/A":
                lines.append(f"- **Current Value:** {value}")
            if param_domain:
                lines.append(f"- **Domain:** {param_domain}")

            # Check for range constraints
            range_elem = col.find("range")
            if range_elem is not None:
                rmin = range_elem.get("min", "")
                rmax = range_elem.get("max", "")
                granularity = range_elem.get("granularity", "")
                if rmin or rmax:
                    lines.append(f"- **Range:** {rmin} to {rmax}")
                if granularity:
                    lines.append(f"- **Step Size:** {granularity}")

            # Check for list members
            members = col.findall(".//member")
            if members:
                vals = [m.get("value", "?") for m in members[:10]]
                lines.append(f"- **Allowed Values:** {', '.join(vals)}")
                if len(members) > 10:
                    lines.append(f"  _(and {len(members) - 10} more)_")

            lines.append("")

        return "\n".join(lines)

    except Exception as e:
        return f"Error listing parameters: {type(e).__name__}: {e}"


@mcp.tool(
    name="tableau_modify_connection",
    annotations={
        "title": "Modify Datasource Connection",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_modify_connection(params: ModifyConnectionInput) -> str:
    """Modify the connection details (server, database, file path, etc.) of a datasource.

    Only the attributes you provide will be changed; others remain untouched.
    Call tableau_save_workbook afterwards to persist.

    Args:
        params (ModifyConnectionInput): Contains filepath, datasource_name, and
            optional server, port, dbname, username, filename fields.

    Returns:
        str: Summary of changes made, or error message.
    """
    try:
        tree = _parse_workbook(params.filepath)
        ds, ds_caption = _find_datasource(tree, params.datasource_name)
        conn = ds.find(".//connection")

        if conn is None:
            return f"Error: No connection element found in datasource '{ds_caption}'."

        changes = []
        for attr, value in [
            ("server", params.server),
            ("port", params.port),
            ("dbname", params.dbname),
            ("username", params.username),
            ("filename", params.filename),
        ]:
            if value is not None:
                old = conn.get(attr, "(not set)")
                conn.set(attr, value)
                changes.append(f"- **{attr}:** `{old}` → `{value}`")

        if not changes:
            return "No changes specified. Provide at least one of: server, port, dbname, username, filename."

        _workbook_cache[os.path.expanduser(params.filepath)] = tree

        return (
            f"Modified connection for datasource '{ds_caption}':\n\n"
            + "\n".join(changes)
            + "\n\n**Important:** Call `tableau_save_workbook` to persist these changes."
        )

    except Exception as e:
        return f"Error modifying connection: {type(e).__name__}: {e}"


@mcp.tool(
    name="tableau_save_workbook",
    annotations={
        "title": "Save Modified Workbook",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_save_workbook(params: SaveWorkbookInput) -> str:
    """Save a modified workbook back to disk.

    By default creates a timestamped .bak backup of the original file before
    overwriting. You can also specify an alternative output_path to save a copy.

    Args:
        params (SaveWorkbookInput): Contains filepath, optional output_path,
            and create_backup flag.

    Returns:
        str: Confirmation with backup path and save location.
    """
    try:
        filepath = os.path.expanduser(params.filepath)
        tree = _workbook_cache.get(filepath)
        if tree is None:
            return (
                "Error: No modifications found in memory for this workbook. "
                "Use a read or modify tool first, then call save."
            )

        output = os.path.expanduser(params.output_path) if params.output_path else filepath

        # Create backup
        backup_path = None
        if params.create_backup and os.path.exists(output):
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            backup_path = f"{output}.{ts}.bak"
            shutil.copy2(output, backup_path)

        if filepath.endswith(".twbx"):
            # TWBX is a ZIP archive — we need to replace the .twb inside it
            # Use the backup (or original) as the source ZIP
            source_zip = backup_path if backup_path else filepath
            # If no backup was created but we're overwriting, we need a temp copy
            if source_zip == filepath:
                tmp_copy = filepath + ".tmp_save"
                shutil.copy2(filepath, tmp_copy)
                source_zip = tmp_copy
            else:
                tmp_copy = None

            # Write modified XML to a temp .twb file
            tmp_twb = tempfile.mktemp(suffix=".twb")
            tree.write(tmp_twb, xml_declaration=True, encoding="utf-8", pretty_print=True)

            # Rebuild the TWBX: copy all non-.twb entries from original, then add new .twb
            tmp_twbx = tempfile.mktemp(suffix=".twbx")
            with zipfile.ZipFile(source_zip, "r") as zin, \
                 zipfile.ZipFile(tmp_twbx, "w", zipfile.ZIP_DEFLATED) as zout:
                twb_name = None
                for item in zin.infolist():
                    if item.filename.endswith(".twb"):
                        twb_name = item.filename
                    else:
                        # Copy non-TWB entries (hyper, images, etc.) as-is
                        zout.writestr(item, zin.read(item.filename))
                # Add the modified TWB
                if twb_name is None:
                    twb_name = os.path.splitext(os.path.basename(filepath))[0] + ".twb"
                zout.write(tmp_twb, twb_name)

            # Move the new TWBX to the output path
            shutil.move(tmp_twbx, output)

            # Cleanup
            os.remove(tmp_twb)
            if tmp_copy and os.path.exists(tmp_copy):
                os.remove(tmp_copy)
        else:
            # Plain .twb — write XML directly
            tree.write(output, xml_declaration=True, encoding="utf-8", pretty_print=True)

        # Clear cache for this file
        if filepath in _workbook_cache:
            del _workbook_cache[filepath]

        result = f"Workbook saved to `{output}`."
        if backup_path:
            result += f"\nBackup created at `{backup_path}`."
        return result

    except Exception as e:
        return f"Error saving workbook: {type(e).__name__}: {e}"


# =============================================================================
# Tier 1: Parameters (Create / Remove / Modify)
# =============================================================================


def _next_parameter_name(params_ds: etree._Element) -> str:
    """Find the next available [Parameter N] internal name."""
    existing = set()
    for col in params_ds.findall("column"):
        name = col.get("name", "")
        m = re.match(r"\[Parameter (\d+)\]", name)
        if m:
            existing.add(int(m.group(1)))
    n = 1
    while n in existing:
        n += 1
    return f"[Parameter {n}]"


def _format_param_value(value: str, datatype: str) -> str:
    """Format a parameter value for Tableau XML (strings get quotes)."""
    if datatype == "string":
        if not value.startswith('"'):
            value = f'"{value}"'
    return value


@mcp.tool(
    name="tableau_add_parameter",
    annotations={
        "title": "Add a Parameter",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": False,
        "openWorldHint": False,
    },
)
async def tableau_add_parameter(params: AddParameterInput) -> str:
    """Add a new parameter to a Tableau workbook.

    Creates a parameter with the specified type, default value, and constraints.
    Supports range parameters (with min/max/step), list parameters (dropdown),
    and all-value parameters. Call tableau_save_workbook afterwards to persist.

    Args:
        params: Contains filepath, param_name, datatype, current_value,
            domain_type, and optional range/list constraints.

    Returns:
        str: Confirmation message with parameter details.
    """
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        # Find or create the Parameters datasource
        params_ds = root.find(".//datasource[@name='Parameters']")
        if params_ds is None:
            datasources = root.find("datasources")
            if datasources is None:
                datasources = etree.SubElement(root, "datasources")
            params_ds = etree.SubElement(datasources, "datasource")
            params_ds.set("name", "Parameters")
            params_ds.set("hasconnection", "false")
            params_ds.set("inline", "true")

        # Check for duplicate
        for col in params_ds.findall("column"):
            existing = col.get("caption", col.get("name", ""))
            if existing.lower() == params.param_name.lower():
                return f"Error: Parameter '{params.param_name}' already exists."

        internal_name = _next_parameter_name(params_ds)
        value = _format_param_value(params.current_value, params.datatype)

        col_elem = etree.SubElement(params_ds, "column")
        col_elem.set("caption", params.param_name)
        col_elem.set("datatype", params.datatype)
        col_elem.set("name", internal_name)
        col_elem.set("param-domain-type", params.domain_type)
        col_elem.set("value", value)

        if params.datatype in ("integer", "real"):
            col_elem.set("role", "measure")
            col_elem.set("type", "quantitative")
        else:
            col_elem.set("role", "dimension")
            col_elem.set("type", "nominal")

        calc_elem = etree.SubElement(col_elem, "calculation")
        calc_elem.set("class", "tableau")
        calc_elem.set("formula", value)

        if params.domain_type == "range" and (params.min_value or params.max_value):
            range_elem = etree.SubElement(col_elem, "range")
            if params.min_value:
                range_elem.set("min", params.min_value)
            if params.max_value:
                range_elem.set("max", params.max_value)
            if params.step_size:
                range_elem.set("granularity", params.step_size)

        if params.domain_type == "list" and params.allowed_values:
            members_elem = etree.SubElement(col_elem, "members")
            for val in params.allowed_values:
                member = etree.SubElement(members_elem, "member")
                member.set("value", _format_param_value(val, params.datatype))

        _workbook_cache[os.path.expanduser(params.filepath)] = tree

        result = (
            f"Successfully added parameter:\n\n"
            f"- **Name:** {params.param_name}\n"
            f"- **Internal:** `{internal_name}`\n"
            f"- **Type:** {params.datatype}\n"
            f"- **Default Value:** {params.current_value}\n"
            f"- **Domain:** {params.domain_type}\n"
        )
        if params.domain_type == "range" and params.min_value:
            result += f"- **Range:** {params.min_value} to {params.max_value}"
            if params.step_size:
                result += f" (step: {params.step_size})"
            result += "\n"
        if params.domain_type == "list" and params.allowed_values:
            result += f"- **Allowed Values:** {', '.join(params.allowed_values)}\n"
        result += "\n**Important:** Call `tableau_save_workbook` to persist this change."
        return result

    except Exception as e:
        return f"Error adding parameter: {type(e).__name__}: {e}"


@mcp.tool(
    name="tableau_remove_parameter",
    annotations={
        "title": "Remove a Parameter",
        "readOnlyHint": False,
        "destructiveHint": True,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_remove_parameter(params: RemoveParameterInput) -> str:
    """Remove a parameter from a Tableau workbook.

    Args:
        params: Contains filepath and param_name.

    Returns:
        str: Confirmation or error message.
    """
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        params_ds = root.find(".//datasource[@name='Parameters']")
        if params_ds is None:
            return "No parameters found in this workbook."

        for col in params_ds.findall("column"):
            caption = col.get("caption", col.get("name", ""))
            if caption.lower() == params.param_name.lower():
                params_ds.remove(col)
                _workbook_cache[os.path.expanduser(params.filepath)] = tree
                return (
                    f"Successfully removed parameter '{caption}'.\n\n"
                    f"**Important:** Call `tableau_save_workbook` to persist this change."
                )

        available = [col.get("caption", col.get("name", "?")) for col in params_ds.findall("column")]
        return f"Parameter '{params.param_name}' not found. Available: {', '.join(available)}"

    except Exception as e:
        return f"Error removing parameter: {type(e).__name__}: {e}"


@mcp.tool(
    name="tableau_modify_parameter",
    annotations={
        "title": "Modify a Parameter",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_modify_parameter(params: ModifyParameterInput) -> str:
    """Modify an existing parameter's value, range, or allowed values.

    Only the attributes you provide will be changed; others remain untouched.
    Call tableau_save_workbook afterwards to persist.

    Args:
        params: Contains filepath, param_name, and optional new values.

    Returns:
        str: Summary of changes made.
    """
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        params_ds = root.find(".//datasource[@name='Parameters']")
        if params_ds is None:
            return "No parameters found in this workbook."

        target_col = None
        for col in params_ds.findall("column"):
            caption = col.get("caption", col.get("name", ""))
            if caption.lower() == params.param_name.lower():
                target_col = col
                break

        if target_col is None:
            available = [col.get("caption", col.get("name", "?")) for col in params_ds.findall("column")]
            return f"Parameter '{params.param_name}' not found. Available: {', '.join(available)}"

        changes = []
        datatype = target_col.get("datatype", "string")

        if params.new_value is not None:
            formatted = _format_param_value(params.new_value, datatype)
            target_col.set("value", formatted)
            calc = target_col.find("calculation")
            if calc is not None:
                calc.set("formula", formatted)
            changes.append(f"Value → {params.new_value}")

        range_elem = target_col.find("range")
        if params.new_min is not None or params.new_max is not None or params.new_step is not None:
            if range_elem is None:
                range_elem = etree.SubElement(target_col, "range")
            if params.new_min is not None:
                range_elem.set("min", params.new_min)
                changes.append(f"Min → {params.new_min}")
            if params.new_max is not None:
                range_elem.set("max", params.new_max)
                changes.append(f"Max → {params.new_max}")
            if params.new_step is not None:
                range_elem.set("granularity", params.new_step)
                changes.append(f"Step → {params.new_step}")

        if params.new_allowed_values is not None:
            old_members = target_col.find("members")
            if old_members is not None:
                target_col.remove(old_members)
            members_elem = etree.SubElement(target_col, "members")
            for val in params.new_allowed_values:
                member = etree.SubElement(members_elem, "member")
                member.set("value", _format_param_value(val, datatype))
            changes.append(f"Allowed values → {', '.join(params.new_allowed_values)}")

        if not changes:
            return "No changes specified. Provide at least one of: new_value, new_min, new_max, new_step, new_allowed_values."

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"Modified parameter '{params.param_name}':\n\n"
            + "\n".join(f"- {c}" for c in changes)
            + "\n\n**Important:** Call `tableau_save_workbook` to persist."
        )

    except Exception as e:
        return f"Error modifying parameter: {type(e).__name__}: {e}"


# =============================================================================
# Tier 1: Sets (Create / List / Remove)
# =============================================================================


@mcp.tool(
    name="tableau_add_set",
    annotations={
        "title": "Add a Set",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": False,
        "openWorldHint": False,
    },
)
async def tableau_add_set(params: AddSetInput) -> str:
    """Add a set to a datasource in a Tableau workbook.

    Supports manual sets (explicit member list) and Top N sets (top/bottom N
    by a measure). Call tableau_save_workbook afterwards to persist.

    Args:
        params: Contains filepath, datasource_name, set_name, field_name,
            and either members (manual) or top_n/top_by_field (Top N).

    Returns:
        str: Confirmation with set details.
    """
    try:
        tree = _parse_workbook(params.filepath)
        ds, ds_caption = _find_datasource(tree, params.datasource_name)

        for grp in ds.findall("group"):
            if grp.get("caption", "").lower() == params.set_name.lower():
                return f"Error: A set named '{params.set_name}' already exists in '{ds_caption}'."

        internal_name = f"[{params.set_name}]"

        group_elem = _insert_in_ds_order(ds, "group")
        group_elem.set("caption", params.set_name)
        group_elem.set("name", internal_name)
        group_elem.set("name-style", "unqualified")
        group_elem.set("{http://www.tableausoftware.com/xml/user}ui-builder", "filter-group")

        if params.members:
            gf_union = etree.SubElement(group_elem, "groupfilter")
            gf_union.set("function", "union")
            gf_union.set("{http://www.tableausoftware.com/xml/user}ui-marker", "filter-group")

            for member_val in params.members:
                gf_member = etree.SubElement(gf_union, "groupfilter")
                gf_member.set("function", "member")
                gf_member.set("level", f"[{params.field_name}]")
                gf_member.set("member", f'"{member_val}"')

            set_type = "manual"
            detail = f"Members: {', '.join(params.members)}"

        elif params.top_n and params.top_by_field:
            gf_top = etree.SubElement(group_elem, "groupfilter")
            gf_top.set("count", str(params.top_n))
            gf_top.set("end", params.top_direction)
            gf_top.set("field", f"[{params.field_name}]")
            gf_top.set("function", "end")
            gf_top.set("units", "count")
            gf_top.set("{http://www.tableausoftware.com/xml/user}ui-marker", "filter-group")
            gf_top.set(
                "{http://www.tableausoftware.com/xml/user}ui-filter-by-field",
                f"[none:{params.top_by_field}:qk]",
            )

            set_type = f"Top {params.top_n}" if params.top_direction == "top" else f"Bottom {params.top_n}"
            detail = f"By: {params.top_by_field}"

        else:
            return "Error: Provide either 'members' (for manual set) or 'top_n' + 'top_by_field' (for Top N set)."

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"Successfully added set to datasource '{ds_caption}':\n\n"
            f"- **Name:** {params.set_name}\n"
            f"- **Field:** {params.field_name}\n"
            f"- **Type:** {set_type}\n"
            f"- **{detail}**\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )

    except Exception as e:
        return f"Error adding set: {type(e).__name__}: {e}"


@mcp.tool(
    name="tableau_list_sets",
    annotations={
        "title": "List Sets in a Datasource",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_list_sets(params: DatasourceSelector) -> str:
    """List all sets defined in a datasource.

    Args:
        params: Contains filepath and optional datasource_name.

    Returns:
        str: Markdown list of sets with their type and configuration.
    """
    try:
        tree = _parse_workbook(params.filepath)
        ds, ds_caption = _find_datasource(tree, params.datasource_name)

        sets = []
        for grp in ds.findall("group"):
            ui_builder = grp.get("{http://www.tableausoftware.com/xml/user}ui-builder", "")
            if ui_builder == "filter-group":
                sets.append(grp)

        if not sets:
            return f"No sets found in datasource '{ds_caption}'."

        lines = [f"# Sets in '{ds_caption}'\n"]
        for s in sets:
            name = s.get("caption", s.get("name", "?"))
            lines.append(f"### {name}")

            gf = s.find("groupfilter")
            if gf is not None:
                func = gf.get("function", "")
                if func == "union":
                    members = gf.findall("groupfilter")
                    member_vals = [m.get("member", "?").replace('"', '') for m in members]
                    lines.append(f"- **Type:** Manual set")
                    lines.append(f"- **Members ({len(member_vals)}):** {', '.join(member_vals[:10])}")
                    if len(member_vals) > 10:
                        lines.append(f"  _(and {len(member_vals) - 10} more)_")
                elif func == "end":
                    count = gf.get("count", "?")
                    direction = gf.get("end", "top")
                    field = gf.get("field", "?")
                    by_field = gf.get("{http://www.tableausoftware.com/xml/user}ui-filter-by-field", "?")
                    lines.append(f"- **Type:** {'Top' if direction == 'top' else 'Bottom'} {count}")
                    lines.append(f"- **Field:** {field}")
                    lines.append(f"- **Ranked by:** {by_field}")
                elif func == "bucket":
                    field = gf.get("expression", "?")
                    size_gf = gf.find("groupfilter")
                    size = size_gf.get("expression", "?") if size_gf is not None else "?"
                    lines.append(f"- **Type:** Bin")
                    lines.append(f"- **Field:** {field}")
                    lines.append(f"- **Bin Size:** {size}")
                else:
                    lines.append(f"- **Type:** {func}")
            lines.append("")

        return "\n".join(lines)

    except Exception as e:
        return f"Error listing sets: {type(e).__name__}: {e}"


@mcp.tool(
    name="tableau_remove_set",
    annotations={
        "title": "Remove a Set",
        "readOnlyHint": False,
        "destructiveHint": True,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_remove_set(params: RemoveSetInput) -> str:
    """Remove a set from a datasource.

    Args:
        params: Contains filepath, datasource_name, and set_name.

    Returns:
        str: Confirmation or error message.
    """
    try:
        tree = _parse_workbook(params.filepath)
        ds, ds_caption = _find_datasource(tree, params.datasource_name)

        for grp in ds.findall("group"):
            caption = grp.get("caption", grp.get("name", ""))
            if caption.lower() == params.set_name.lower():
                ds.remove(grp)
                _workbook_cache[os.path.expanduser(params.filepath)] = tree
                return (
                    f"Successfully removed set '{caption}' from '{ds_caption}'.\n\n"
                    f"**Important:** Call `tableau_save_workbook` to persist."
                )

        return f"Set '{params.set_name}' not found in datasource '{ds_caption}'."

    except Exception as e:
        return f"Error removing set: {type(e).__name__}: {e}"


# =============================================================================
# Tier 2: Groups, Bins, Formatting, Aliases, Folders, Datasource Filters
# =============================================================================


@mcp.tool(
    name="tableau_add_group",
    annotations={
        "title": "Add a Custom Group",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": False,
        "openWorldHint": False,
    },
)
async def tableau_add_group(params: AddGroupInput) -> str:
    """Add a custom group to a datasource (combines dimension values into named groups).

    Example: Group states into 'Northeast', 'West Coast', etc.
    Call tableau_save_workbook afterwards to persist.

    Args:
        params: Contains filepath, datasource_name, group_name, field_name,
            and groups dict mapping group labels to member lists.

    Returns:
        str: Confirmation with group details.
    """
    try:
        tree = _parse_workbook(params.filepath)
        ds, ds_caption = _find_datasource(tree, params.datasource_name)

        for grp in ds.findall("group"):
            if grp.get("caption", "").lower() == params.group_name.lower():
                return f"Error: A group named '{params.group_name}' already exists in '{ds_caption}'."

        internal_name = f"[{params.group_name}]"

        # 1. Add the Column definition (Tableau needs this for groups as dimensions)
        col_elem = _insert_in_ds_order(ds, "column")
        col_elem.set("caption", params.group_name)
        col_elem.set("datatype", "string")
        col_elem.set("name", internal_name)
        col_elem.set("role", "dimension")
        col_elem.set("type", "nominal")

        calc_elem = etree.SubElement(col_elem, "calculation")
        calc_elem.set("class", "categorical-bin")
        calc_elem.set("column", f"[{params.field_name}]")
        calc_elem.set("new-bin", "true")

        # 2. Add the Group definition
        group_elem = _insert_in_ds_order(ds, "group")
        group_elem.set("caption", params.group_name)
        group_elem.set("name", internal_name)
        group_elem.set("name-style", "unqualified")
        group_elem.set("{http://www.tableausoftware.com/xml/user}ui-builder", "group-filter")

        # Tableau requires exactly ONE root <groupfilter> inside <group>
        root_gf = etree.SubElement(group_elem, "groupfilter")
        root_gf.set("function", "union")
        root_gf.set("{http://www.tableausoftware.com/xml/user}ui-domain", "relevant")
        root_gf.set("{http://www.tableausoftware.com/xml/user}ui-enumeration", "inclusive")
        root_gf.set("{http://www.tableausoftware.com/xml/user}ui-marker", "enumerate")

        for group_label, members in params.groups.items():
            gf_group = etree.SubElement(root_gf, "groupfilter")
            gf_group.set("function", "union")
            gf_group.set("{http://www.tableausoftware.com/xml/user}ui-marker", "group-member")
            gf_group.set("{http://www.tableausoftware.com/xml/user}ui-group-name", group_label)

            for member_val in members:
                gf_member = etree.SubElement(gf_group, "groupfilter")
                gf_member.set("function", "member")
                gf_member.set("level", f"[{params.field_name}]")
                gf_member.set("member", f'"{member_val}"')

        _workbook_cache[os.path.expanduser(params.filepath)] = tree

        summary = ", ".join(f"{label} ({len(members)})" for label, members in params.groups.items())
        return (
            f"Successfully added group to datasource '{ds_caption}':\n\n"
            f"- **Name:** {params.group_name}\n"
            f"- **Field:** {params.field_name}\n"
            f"- **Groups:** {summary}\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )

    except Exception as e:
        return f"Error adding group: {type(e).__name__}: {e}"


@mcp.tool(
    name="tableau_add_bin",
    annotations={
        "title": "Add a Bin Field",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": False,
        "openWorldHint": False,
    },
)
async def tableau_add_bin(params: AddBinInput) -> str:
    """Add a bin field to a datasource (groups numeric values into ranges).

    Example: Sales binned at 1000 creates ranges $0-$1K, $1K-$2K, etc.
    Call tableau_save_workbook afterwards to persist.

    Args:
        params: Contains filepath, datasource_name, field_name, bin_size,
            and optional bin_name.

    Returns:
        str: Confirmation with bin details.
    """
    try:
        tree = _parse_workbook(params.filepath)
        ds, ds_caption = _find_datasource(tree, params.datasource_name)

        display_name = params.bin_name or f"{params.field_name} (bin)"
        internal_name = f"[{display_name}]"

        # Check for duplicate
        for col in ds.findall("column"):
            if col.get("caption", "").lower() == display_name.lower():
                return f"Error: A bin named '{display_name}' already exists in '{ds_caption}'."

        # Bins in Tableau are <column> elements with a <calculation class="bin"> child.
        # Real Tableau XML structure:
        #   <column aggregation='None' caption='Sales (bin)' datatype='integer'
        #          name='[Sales (bin)]' role='dimension' type='ordinal'>
        #     <calculation class='bin' decimals='0' formula='[Sales]' peg='0' size='500' />
        #   </column>
        col_elem = _insert_in_ds_order(ds, "column")
        col_elem.set("aggregation", "None")
        col_elem.set("caption", display_name)
        col_elem.set("datatype", "integer")
        col_elem.set("name", internal_name)
        col_elem.set("role", "dimension")
        col_elem.set("type", "ordinal")

        calc_elem = etree.SubElement(col_elem, "calculation")
        calc_elem.set("class", "bin")
        calc_elem.set("decimals", "0")
        calc_elem.set("formula", f"[{params.field_name}]")
        calc_elem.set("peg", "0")
        calc_elem.set("size", str(int(params.bin_size)) if params.bin_size == int(params.bin_size) else str(params.bin_size))

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"Successfully added bin to datasource '{ds_caption}':\n\n"
            f"- **Name:** {display_name}\n"
            f"- **Field:** {params.field_name}\n"
            f"- **Bin Size:** {params.bin_size}\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )

    except Exception as e:
        return f"Error adding bin: {type(e).__name__}: {e}"


@mcp.tool(
    name="tableau_format_field",
    annotations={
        "title": "Format a Field",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_format_field(params: FormatFieldInput) -> str:
    """Set the number or date format on a field in a datasource.

    Common format strings: '$#,##0', '0.0%', '#,##0.00', 'MM/DD/YYYY',
    '$#,##0.00', '0.0', '#,##0'.
    Call tableau_save_workbook afterwards to persist.

    Args:
        params: Contains filepath, datasource_name, field_name, format_string.

    Returns:
        str: Confirmation with format details.
    """
    try:
        tree = _parse_workbook(params.filepath)
        ds, ds_caption = _find_datasource(tree, params.datasource_name)

        target_col = None
        for col in ds.findall(".//column"):
            caption = col.get("caption", "")
            name = col.get("name", "").strip("[]")
            if params.field_name.lower() in (caption.lower(), name.lower()):
                target_col = col
                break

        if target_col is None:
            target_col = etree.SubElement(ds, "column")
            target_col.set("name", f"[{params.field_name}]")
            target_col.set("caption", params.field_name)

        for fmt in target_col.findall("format"):
            if fmt.get("attr") == "format-string":
                target_col.remove(fmt)

        fmt_elem = etree.SubElement(target_col, "format")
        fmt_elem.set("attr", "format-string")
        fmt_elem.set("value", params.format_string)

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"Successfully formatted field in datasource '{ds_caption}':\n\n"
            f"- **Field:** {params.field_name}\n"
            f"- **Format:** `{params.format_string}`\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )

    except Exception as e:
        return f"Error formatting field: {type(e).__name__}: {e}"


@mcp.tool(
    name="tableau_add_alias",
    annotations={
        "title": "Add Aliases to a Field",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_add_alias(params: AddAliasInput) -> str:
    """Add aliases (renamed display values) to a dimension field.

    Example: Rename 'Standard Class' to 'Standard', 'First Class' to 'Express'.
    Call tableau_save_workbook afterwards to persist.

    Args:
        params: Contains filepath, datasource_name, field_name, and aliases dict.

    Returns:
        str: Confirmation with alias details.
    """
    try:
        tree = _parse_workbook(params.filepath)
        ds, ds_caption = _find_datasource(tree, params.datasource_name)

        target_col = None
        for col in ds.findall(".//column"):
            caption = col.get("caption", "")
            name = col.get("name", "").strip("[]")
            if params.field_name.lower() in (caption.lower(), name.lower()):
                target_col = col
                break

        if target_col is None:
            target_col = etree.SubElement(ds, "column")
            target_col.set("name", f"[{params.field_name}]")
            target_col.set("caption", params.field_name)

        old_aliases = target_col.find("aliases")
        if old_aliases is not None:
            target_col.remove(old_aliases)

        aliases_elem = etree.SubElement(target_col, "aliases")
        aliases_elem.set("enabled", "yes")
        for original, alias in params.aliases.items():
            alias_elem = etree.SubElement(aliases_elem, "alias")
            alias_elem.set("key", f'"{original}"')
            alias_elem.set("value", alias)

        _workbook_cache[os.path.expanduser(params.filepath)] = tree

        summary = ", ".join(f"'{k}' → '{v}'" for k, v in params.aliases.items())
        return (
            f"Successfully added aliases to field in datasource '{ds_caption}':\n\n"
            f"- **Field:** {params.field_name}\n"
            f"- **Aliases:** {summary}\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )

    except Exception as e:
        return f"Error adding aliases: {type(e).__name__}: {e}"


@mcp.tool(
    name="tableau_organize_folders",
    annotations={
        "title": "Organize Fields into Folders",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_organize_folders(params: OrganizeFoldersInput) -> str:
    """Create or update a folder in a datasource to organize fields.

    Fields placed in folders appear grouped in the data pane for cleaner navigation.
    Call tableau_save_workbook afterwards to persist.

    Args:
        params: Contains filepath, datasource_name, folder_name, role, field_names.

    Returns:
        str: Confirmation with folder details.
    """
    try:
        tree = _parse_workbook(params.filepath)
        ds, ds_caption = _find_datasource(tree, params.datasource_name)

        # Folders must live inside <folders-common>, not directly in datasource
        folders_common = ds.find("folders-common")
        if folders_common is None:
            folders_common = _insert_in_ds_order(ds, "folders-common")

        target_folder = None
        for folder in folders_common.findall("folder"):
            if folder.get("name", "").lower() == params.folder_name.lower():
                target_folder = folder
                break

        if target_folder is None:
            target_folder = etree.SubElement(folders_common, "folder")
            target_folder.set("name", params.folder_name)
            # Note: Tableau's <folder> inside <folders-common> does NOT use a 'role' attribute
        else:
            for item in target_folder.findall("folder-item"):
                target_folder.remove(item)

        for field in params.field_names:
            item = etree.SubElement(target_folder, "folder-item")
            item.set("name", f"[{field}]")
            item.set("type", "field")

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"Successfully organized folder in datasource '{ds_caption}':\n\n"
            f"- **Folder:** {params.folder_name}\n"
            f"- **Role:** {params.role}\n"
            f"- **Fields ({len(params.field_names)}):** {', '.join(params.field_names)}\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )

    except Exception as e:
        return f"Error organizing folders: {type(e).__name__}: {e}"


@mcp.tool(
    name="tableau_add_datasource_filter",
    annotations={
        "title": "Add a Datasource Filter",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_add_datasource_filter(params: AddDatasourceFilterInput) -> str:
    """Add a pre-filter at the datasource level.

    Datasource filters apply to ALL worksheets using this datasource. Supports
    categorical include/exclude and range filters.
    Call tableau_save_workbook afterwards to persist.

    Args:
        params: Contains filepath, datasource_name, field_name, and filter criteria.

    Returns:
        str: Confirmation with filter details.
    """
    try:
        tree = _parse_workbook(params.filepath)
        ds, ds_caption = _find_datasource(tree, params.datasource_name)

        field_ref = f"[{params.field_name}]"

        if params.include_values:
            filter_elem = _insert_in_ds_order(ds, "filter")
            filter_elem.set("class", "categorical")
            filter_elem.set("column", field_ref)

            groupfilter = etree.SubElement(filter_elem, "groupfilter")
            groupfilter.set("function", "union")
            groupfilter.set("{http://www.tableausoftware.com/xml/user}ui-domain", "relevant")
            groupfilter.set("{http://www.tableausoftware.com/xml/user}ui-enumeration", "inclusive")
            groupfilter.set("{http://www.tableausoftware.com/xml/user}ui-marker", "enumerate")

            for val in params.include_values:
                gf = etree.SubElement(groupfilter, "groupfilter")
                gf.set("function", "member")
                gf.set("level", field_ref)
                gf.set("member", f'"{val}"')

            detail = f"Include: {', '.join(params.include_values)}"

        elif params.exclude_values:
            filter_elem = _insert_in_ds_order(ds, "filter")
            filter_elem.set("class", "categorical")
            filter_elem.set("column", field_ref)

            groupfilter = etree.SubElement(filter_elem, "groupfilter")
            groupfilter.set("function", "union")
            groupfilter.set("{http://www.tableausoftware.com/xml/user}ui-domain", "relevant")
            groupfilter.set("{http://www.tableausoftware.com/xml/user}ui-enumeration", "exclusive")
            groupfilter.set("{http://www.tableausoftware.com/xml/user}ui-marker", "enumerate")

            for val in params.exclude_values:
                gf = etree.SubElement(groupfilter, "groupfilter")
                gf.set("function", "member")
                gf.set("level", field_ref)
                gf.set("member", f'"{val}"')

            detail = f"Exclude: {', '.join(params.exclude_values)}"

        elif params.min_value or params.max_value:
            filter_elem = _insert_in_ds_order(ds, "filter")
            filter_elem.set("class", "quantitative")
            filter_elem.set("column", field_ref)
            filter_elem.set("included-values", "in-range")

            if params.min_value:
                filter_elem.set("min", params.min_value)
            if params.max_value:
                filter_elem.set("max", params.max_value)

            detail = f"Range: {params.min_value or '...'} to {params.max_value or '...'}"

        else:
            return "Error: Provide include_values, exclude_values, or min_value/max_value."

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"Successfully added datasource filter to '{ds_caption}':\n\n"
            f"- **Field:** {params.field_name}\n"
            f"- **Filter:** {detail}\n\n"
            f"This filter applies to ALL worksheets using this datasource.\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )

    except Exception as e:
        return f"Error adding datasource filter: {type(e).__name__}: {e}"


# =============================================================================
# Hyper Data Query Tools
# =============================================================================

@mcp.tool(
    name="tableau_list_hyper_tables",
    annotations={
        "title": "List Tables in a Hyper Extract",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_list_hyper_tables(params: HyperFileInput) -> str:
    """List all tables and schemas in a .hyper extract file.

    Works with both .hyper files directly and .twbx files (automatically
    extracts the .hyper from inside the archive).

    This is the first tool to call when exploring data in a Tableau extract.
    It shows you which tables are available so you can then use
    tableau_describe_hyper_table and tableau_query_hyper.

    Args:
        params (HyperFileInput): Contains filepath to .hyper or .twbx file.

    Returns:
        str: Markdown list of all schemas and tables found in the extract.
    """
    try:
        hyper_path = _resolve_hyper_path(params.filepath)

        with _get_hyper_process() as hyper:
            with Connection(endpoint=hyper.endpoint, database=hyper_path) as conn:
                catalog = conn.catalog

                # Get all schemas
                schemas = catalog.get_schema_names()
                lines = [f"# Tables in '{os.path.basename(params.filepath)}'\n"]

                total_tables = 0
                for schema in schemas:
                    tables = catalog.get_table_names(schema)
                    if tables:
                        lines.append(f"## Schema: `{schema}`\n")
                        for table in tables:
                            table_def = catalog.get_table_definition(table)
                            col_count = len(table_def.columns)
                            # Get row count
                            row_count_result = conn.execute_scalar_query(
                                f'SELECT COUNT(*) FROM {table}'
                            )
                            lines.append(
                                f"- **{table.name}** — {col_count} columns, "
                                f"{row_count_result:,} rows"
                            )
                            total_tables += 1

                if total_tables == 0:
                    return "No tables found in this Hyper file."

                lines.append(f"\n**Total:** {total_tables} table(s)")
                lines.append(
                    "\n_Use `tableau_describe_hyper_table` to see columns, "
                    "or `tableau_query_hyper` to run SQL queries._"
                )
                return "\n".join(lines)

    except Exception as e:
        return f"Error listing Hyper tables: {type(e).__name__}: {e}"


@mcp.tool(
    name="tableau_describe_hyper_table",
    annotations={
        "title": "Describe a Hyper Table (Columns and Types)",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_describe_hyper_table(params: HyperTableInput) -> str:
    """Show column names, data types, and nullability for a table in a Hyper extract.

    Also returns the total row count and sample values for each column.
    Use this to understand the data structure before writing SQL queries.

    Args:
        params (HyperTableInput): Contains filepath, optional table_name and schema_name.

    Returns:
        str: Markdown table of column details with sample data.
    """
    try:
        hyper_path = _resolve_hyper_path(params.filepath)

        with _get_hyper_process() as hyper:
            with Connection(endpoint=hyper.endpoint, database=hyper_path) as conn:
                schema = params.schema_name or "Extract"

                # Find the table
                all_tables = conn.catalog.get_table_names(schema)
                if not all_tables:
                    return f"No tables found in schema '{schema}'."

                if params.table_name is None:
                    if len(all_tables) == 1:
                        target_table = all_tables[0]
                    else:
                        names = [str(t) for t in all_tables]
                        return (
                            f"Multiple tables found in schema '{schema}'. "
                            f"Please specify table_name. Available: {', '.join(names)}"
                        )
                else:
                    target_table = TableName(schema, params.table_name)
                    # Verify it exists
                    if not conn.catalog.has_table(target_table):
                        names = [str(t) for t in all_tables]
                        return (
                            f"Table '{params.table_name}' not found in schema '{schema}'. "
                            f"Available: {', '.join(names)}"
                        )

                table_def = conn.catalog.get_table_definition(target_table)
                row_count = conn.execute_scalar_query(f"SELECT COUNT(*) FROM {target_table}")

                lines = [
                    f"# Table: `{target_table}`\n",
                    f"**Rows:** {row_count:,}\n",
                    "| # | Column | Type | Nullable |",
                    "|---|--------|------|----------|",
                ]

                for i, col in enumerate(table_def.columns, 1):
                    nullable = "Yes" if col.nullability == col.nullability.NULLABLE else "No"
                    lines.append(f"| {i} | {col.name} | {col.type} | {nullable} |")

                # Sample values (first 3 rows)
                lines.append(f"\n## Sample Data (first 3 rows)\n")
                col_names = [col.name.unescaped for col in table_def.columns]
                sample_query = f"SELECT * FROM {target_table} LIMIT 3"
                rows = list(conn.execute_list_query(sample_query))

                if rows:
                    # Header
                    lines.append("| " + " | ".join(col_names) + " |")
                    lines.append("|" + "|".join(["---"] * len(col_names)) + "|")
                    for row in rows:
                        vals = [str(v) if v is not None else "NULL" for v in row]
                        # Truncate long values
                        vals = [v[:40] + "..." if len(v) > 40 else v for v in vals]
                        lines.append("| " + " | ".join(vals) + " |")

                lines.append(
                    f"\n_Run SQL queries with `tableau_query_hyper`. "
                    f"Use `FROM {target_table}` in your queries._"
                )
                return "\n".join(lines)

    except Exception as e:
        return f"Error describing table: {type(e).__name__}: {e}"


@mcp.tool(
    name="tableau_query_hyper",
    annotations={
        "title": "Query Hyper Extract Data with SQL",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_query_hyper(params: HyperQueryInput) -> str:
    """Run a SQL query against a Tableau Hyper extract file and return results.

    Supports full SQL including SELECT, WHERE, GROUP BY, ORDER BY, JOINs,
    aggregations (SUM, COUNT, AVG, MIN, MAX), and subqueries.

    Use double-quoted identifiers for table and column names. The default
    table in Tableau extracts is usually "Extract"."Extract".

    Safety: A LIMIT clause is automatically appended if not present in the query,
    using the 'limit' parameter (default 100) to prevent returning millions of rows.

    Examples:
        - SELECT "Category", SUM("Sales") as total FROM "Extract"."Extract" GROUP BY "Category"
        - SELECT "Customer Name", "Sales" FROM "Extract"."Extract" WHERE "Region" = 'West' ORDER BY "Sales" DESC
        - SELECT COUNT(*) FROM "Extract"."Extract" WHERE "Profit" < 0

    Args:
        params (HyperQueryInput): Contains filepath, sql query, and row limit.

    Returns:
        str: Query results as a Markdown table, plus row count and query info.
    """
    try:
        hyper_path = _resolve_hyper_path(params.filepath)

        # Add LIMIT if not present in the query (safety measure)
        sql = params.sql.strip().rstrip(";")
        sql_upper = sql.upper()
        if "LIMIT" not in sql_upper:
            sql = f"{sql} LIMIT {params.limit}"

        with _get_hyper_process() as hyper:
            with Connection(endpoint=hyper.endpoint, database=hyper_path) as conn:
                # Execute the query
                result = conn.execute_list_query(sql)
                rows = list(result)

                if not rows:
                    return "Query returned 0 rows."

                # Try to get column names from the query result schema
                # The Hyper API returns raw tuples, so we'll infer column names
                # from the SQL SELECT clause
                col_names = _extract_column_names_from_sql(params.sql, len(rows[0]))

                # Format as Markdown table
                lines = [f"# Query Results\n"]
                lines.append(f"**Rows returned:** {len(rows)}")
                if len(rows) == params.limit:
                    lines.append(f"_(Results limited to {params.limit} rows. Increase `limit` for more.)_")
                lines.append("")

                # Header
                lines.append("| " + " | ".join(col_names) + " |")
                lines.append("|" + "|".join(["---"] * len(col_names)) + "|")

                # Data rows
                for row in rows:
                    vals = []
                    for v in row:
                        if v is None:
                            vals.append("NULL")
                        elif isinstance(v, float):
                            vals.append(f"{v:,.2f}")
                        elif isinstance(v, int):
                            vals.append(f"{v:,}")
                        else:
                            s = str(v)
                            s = s[:50] + "..." if len(s) > 50 else s
                            vals.append(s)
                    lines.append("| " + " | ".join(vals) + " |")

                lines.append(f"\n**Query:** `{params.sql}`")
                return "\n".join(lines)

    except Exception as e:
        error_msg = str(e)
        # Provide helpful hints for common errors
        if "does not exist" in error_msg.lower():
            return (
                f"Error: {error_msg}\n\n"
                f"**Hint:** Use `tableau_list_hyper_tables` to see available tables, "
                f"and `tableau_describe_hyper_table` to see column names. "
                f"Table and column names are case-sensitive and must be double-quoted."
            )
        if "syntax error" in error_msg.lower():
            return (
                f"SQL Syntax Error: {error_msg}\n\n"
                f"**Hint:** Use double-quoted identifiers for names: "
                f'`SELECT "Column" FROM "Schema"."Table"`'
            )
        return f"Error executing query: {type(e).__name__}: {e}"


def _extract_column_names_from_sql(sql: str, num_cols: int) -> list[str]:
    """
    Best-effort extraction of column names/aliases from a SELECT statement.
    Falls back to generic Col_1, Col_2, etc.
    """
    try:
        # Find the SELECT ... FROM portion
        sql_upper = sql.upper().strip()
        select_idx = sql_upper.index("SELECT") + 6
        from_idx = sql_upper.index("FROM")
        select_part = sql.strip()[select_idx:from_idx].strip()

        if select_part.strip() == "*":
            return [f"Col_{i+1}" for i in range(num_cols)]

        # Split by commas (rough — doesn't handle nested functions perfectly)
        parts = []
        depth = 0
        current = ""
        for char in select_part:
            if char == "(":
                depth += 1
            elif char == ")":
                depth -= 1
            elif char == "," and depth == 0:
                parts.append(current.strip())
                current = ""
                continue
            current += char
        parts.append(current.strip())

        names = []
        for part in parts:
            # Check for AS alias
            upper_part = part.upper()
            as_idx = upper_part.rfind(" AS ")
            if as_idx != -1:
                alias = part[as_idx + 4:].strip().strip('"').strip("'")
                names.append(alias)
            else:
                # Use the last identifier
                clean = part.strip().strip('"')
                # For functions like SUM("Sales"), extract "Sales"
                if "(" in clean:
                    inner = clean.split("(")[-1].rstrip(")").strip().strip('"')
                    func = clean.split("(")[0].strip()
                    names.append(f"{func}({inner})")
                else:
                    # For "Schema"."Table"."Column", take last part
                    names.append(clean.split(".")[-1].strip('"'))

        # Pad or truncate to match actual column count
        while len(names) < num_cols:
            names.append(f"Col_{len(names)+1}")
        return names[:num_cols]

    except Exception:
        return [f"Col_{i+1}" for i in range(num_cols)]


# =============================================================================
# Main
# =============================================================================

if __name__ == "__main__":
    mcp.run(transport="stdio")
