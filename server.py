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

Tools (Visual Analysis — Read):
  - tableau_analyze_visuals: Analyze worksheet/dashboard visual configuration
  - tableau_list_custom_sql: Extract all Custom SQL queries from datasources
  - tableau_get_field_dependencies: Trace where a field is used across the workbook
  - tableau_list_actions: List all dashboard actions with full details
  - tableau_list_filters: List all filters with types and values
  - tableau_list_tooltips: List tooltip configurations for all worksheets

Tools (Dashboard & Worksheet — Write):
  - tableau_add_action: Add filter/highlight/URL actions to dashboards
  - tableau_remove_action: Remove an action by name
  - tableau_rename_worksheet: Rename worksheet and update all references
  - tableau_set_tooltip: Set or replace customized tooltips on worksheets
  - tableau_create_worksheet: Create a new worksheet with fields, marks, and encodings

Tools (Data Query via Hyper API):
  - tableau_list_hyper_tables: List all tables in a .hyper extract file
  - tableau_describe_hyper_table: Show column names, types, and row count for a table
  - tableau_query_hyper: Run SQL queries against .hyper extract data
"""

import copy
import json
import os
import re
import shutil
import uuid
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

    # 1. Exact match on internal name first
    for ds in real_ds:
        if ds.get("name", "").lower() == datasource_name.lower():
            return ds, ds.get("caption", "") or ds.get("name", "")

    # 2. Match on caption
    caption_matches = []
    for ds in real_ds:
        if ds.get("caption", "").lower() == datasource_name.lower():
            caption_matches.append(ds)

    if len(caption_matches) == 1:
        return caption_matches[0], caption_matches[0].get("caption", "") or caption_matches[0].get("name", "")
    elif len(caption_matches) > 1:
        names = [f"'{ds.get('caption', '')}' (internal: {ds.get('name', '')})" for ds in caption_matches]
        raise ValueError(
            f"Multiple datasources found with caption '{datasource_name}'. "
            f"Please disambiguate by using the internal name instead. "
            f"Matches: {', '.join(names)}"
        )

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
        lines.append("| # | Name | Data Type | Role | Calculated | Format |")
        lines.append("|---|------|-----------|------|------------|--------|")

        for i, col in enumerate(columns, 1):
            name = col.get("caption", col.get("name", "?"))
            dtype = col.get("datatype", "?")
            role = col.get("role", "?")
            has_calc = "Yes" if col.get("calculation") is not None or col.find("calculation") is not None else "No"
            
            # Detect default formatting
            default_format = "-"
            format_elem = col.find(".//format[@attr='numbers']")
            if format_elem is None:
                format_elem = col.find(".//format[@attr='format-string']")
            if format_elem is not None:
                default_format = f"`{format_elem.get('value')}`"
                
            lines.append(f"| {i} | {name} | {dtype} | {role} | {has_calc} | {default_format} |")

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

        if filepath.endswith(".twbx") and output.endswith(".twbx"):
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
# Visual Analysis Tool
# =============================================================================


class AnalyzeVisualsInput(BaseModel):
    """Input for analyzing visual configuration of worksheets and dashboards."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(
        ...,
        description="Absolute path to a .twb or .twbx file",
        min_length=1,
    )
    worksheet_name: Optional[str] = Field(
        default=None,
        description="Specific worksheet name to analyze. If omitted, analyzes all worksheets.",
    )
    dashboard_name: Optional[str] = Field(
        default=None,
        description="Specific dashboard name to analyze. If omitted, analyzes all dashboards.",
    )

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v


def _analyze_worksheet(ws: etree._Element) -> dict:
    """Extract visual configuration from a single worksheet element."""
    info: dict = {"name": ws.get("name", "unnamed")}

    # --- Titles and Subtitles ---
    title_runs = ws.findall(".//layout-options/title/formatted-text/run")
    if title_runs:
        title_text = "".join(run.text for run in title_runs if run.text)
        if title_text.strip():
            info["title"] = title_text.strip()

    # --- Datasource dependencies ---
    deps = ws.findall(".//datasource-dependencies")
    info["datasources"] = [d.get("datasource", "?") for d in deps]

    # --- Table (shelves and panes) ---
    table = ws.find(".//table")
    if table is None:
        info["note"] = "No table/view element found (possibly a text or image sheet)"
        return info

    # --- Grand Totals / Subtotals ---
    totals = []
    if table.find(".//subtotals") is not None:
        totals.append("Subtotals")
    for gt in table.findall("grand-total"):
        gt_type = []
        if gt.get("row") == "true": gt_type.append("Row")
        if gt.get("col") == "true": gt_type.append("Column")
        totals.append(f"Grand Total ({', '.join(gt_type)})")
    if totals:
        info["totals"] = totals

    # Rows and Columns shelves
    rows_elem = table.find("rows")
    cols_elem = table.find("cols")
    info["rows_shelf"] = rows_elem.text.strip() if rows_elem is not None and rows_elem.text else ""
    info["cols_shelf"] = cols_elem.text.strip() if cols_elem is not None and cols_elem.text else ""

    # --- Mark type and Dual Axis ---
    panes = table.findall(".//pane")
    mark_types = set()
    for pane in panes:
        mark_elem = pane.find(".//mark")
        if mark_elem is not None:
            mark_types.add(mark_elem.get("class", "automatic"))
    # Also check style for mark class
    style_marks = table.findall(".//style-rule[@element='mark']")
    for sm in style_marks:
        mc = sm.find(".//mark")
        if mc is not None:
            mark_types.add(mc.get("class", "automatic"))
    info["mark_type"] = list(mark_types) if mark_types else ["automatic"]
    
    if len(panes) > 1:
        info["dual_axis"] = True

    # --- Encodings (color, size, shape, label, detail, tooltip, path) ---
    encodings: dict = {}
    for enc_name in ("color", "size", "shape", "label", "detail", "tooltip", "path", "lod"):
        enc_elems = table.findall(f".//{enc_name}")
        fields = []
        for enc in enc_elems:
            # Check direct column attribute
            col = enc.get("column")
            if col:
                fields.append(col)
            # Check nested encoding-field elements
            for ef in enc.findall(".//encoding-field"):
                fields.append(ef.get("column", ef.get("name", "?")))
            # For labels, check label-parts
            for lp in enc.findall(".//label-part"):
                lp_col = lp.get("column")
                if lp_col:
                    fields.append(lp_col)
        if fields:
            encodings[enc_name] = list(dict.fromkeys(fields))  # dedupe preserving order

    # Also scan pane encodings
    for pane in panes:
        for enc_node in pane.findall("encodings/*"):
            tag = enc_node.tag
            col = enc_node.get("column")
            if col:
                encodings.setdefault(tag, [])
                if col not in encodings[tag]:
                    encodings[tag].append(col)
                # Parse specific palette if available
                palette = enc_node.get("palette")
                if tag == "color" and palette:
                    encodings.setdefault("color_palettes", [])
                    encodings["color_palettes"].append({col: palette})

    # Global explicit mark colors (from style-rule)
    mark_colors = []
    for sr in style_marks:
        for fmt in sr.findall(".//format[@attr='mark-color']"):
            val = fmt.get("value")
            if val and val not in mark_colors:
                mark_colors.append(val)
    if mark_colors:
        encodings["explicit_colors"] = mark_colors

    info["encodings"] = encodings

    # --- Filters (and Measure Names usage) ---
    filters = []
    measure_names_used = False
    for filt in table.findall(".//filter"):
        col = filt.get("column", "?")
        if "[:Measure Names]" in col:
            measure_names_used = True
            
        f_info: dict = {
            "column": col,
            "class": filt.get("class", "?"),
        }
        # Categorical values
        gf = filt.find("groupfilter")
        if gf is not None:
            func = gf.get("function", "")
            f_info["function"] = func
            if func == "member":
                f_info["member"] = gf.get("member", "")
            elif func == "union":
                members = [gf_sub.get("member", "?") for gf_sub in gf.findall("groupfilter") if gf_sub.get("member")]
                f_info["members"] = members[:20]  # cap for readability
                if len(members) > 20:
                    f_info["members_note"] = f"({len(members)} total, showing first 20)"
                    
        filters.append(f_info)
    info["filters"] = filters
    
    if measure_names_used:
        info["measure_names_active"] = True
        
    if "[:Measure Names]" in info.get("rows_shelf", "") or "[:Measure Names]" in info.get("cols_shelf", ""):
        info["measure_names_on_shelf"] = True

    # --- Sorts ---
    sorts = []
    for sort in table.findall(".//sort"):
        sorts.append({
            "column": sort.get("column", "?"),
            "direction": sort.get("direction", "?"),
            "using": sort.get("using", ""),
        })
    info["sorts"] = sorts

    # --- Pages shelf ---
    pages = table.find("pages")
    if pages is not None and pages.text:
        info["pages_shelf"] = pages.text.strip()
        
    # --- Reference Lines ---
    ref_lines = []
    for rl in ws.findall(".//reference-line"):
        col = rl.get("axis-column", "?")
        label = rl.get("label-type", "?")
        value = rl.get("value", "?")
        ref_lines.append(f"Axis: {col}, Label: {label}, Value: {value}")
    if ref_lines:
        info["reference_lines"] = ref_lines
        
    # --- Worksheet Formatting (Background/Font) ---
    ws_formatting = []
    for sr in ws.findall(".//style-rule[@element='worksheet']"):
        for f in sr.findall(".//format"):
            ws_formatting.append(f"{f.get('attr')}={f.get('value')}")
    for sr in ws.findall(".//style-rule[@element='cell']"):
        for f in sr.findall(".//format"):
            ws_formatting.append(f"cell-{f.get('attr')}={f.get('value')}")
    if ws_formatting:
        info["worksheet_formatting"] = ws_formatting

    return info


def _analyze_dashboard(db: etree._Element) -> dict:
    """Extract layout configuration from a single dashboard element."""
    info: dict = {"name": db.get("name", "unnamed")}

    # Size
    size = db.find("size")
    if size is not None:
        info["width"] = size.get("maxwidth", size.get("width", "?"))
        info["height"] = size.get("maxheight", size.get("height", "?"))
        info["sizing_mode"] = size.get("sizing-mode", "automatic")

    # Zones (worksheet placements and other elements)
    zones = []
    for zone in db.findall(".//zone"):
        z_info: dict = {"type": zone.get("type-v2", zone.get("type", "?"))}
        
        # --- Extracts Content ---
        if z_info["type"] in ["text", "title"]:
            text_runs = zone.findall(".//formatted-text/run")
            if text_runs:
                content = "".join(run.text for run in text_runs if run.text)
                if content.strip():
                    z_info["content"] = content.strip()
        elif z_info["type"] in ["image", "web"]:
            url = zone.get("param", "")
            if url:
                z_info["url"] = url
                
        z_name = zone.get("name")
        if z_name:
            z_info["name"] = z_name
        z_param = zone.get("param")
        if z_param and z_info["type"] not in ["image", "web"]:
            z_info["worksheet"] = z_param
        # Position info
        for attr in ("w", "h", "x", "y"):
            val = zone.get(attr)
            if val:
                z_info[attr] = val
        if z_info.get("worksheet") or z_info.get("name") or z_info.get("type"):
            zones.append(z_info)
    info["zones"] = zones

    # Dashboard actions are at the workbook level, we'll handle them separately
    return info


def _analyze_actions(root: etree._Element) -> list:
    """Extract actions (filter, highlight, URL, etc.) from the workbook."""
    actions = []
    # Actions can be under <actions> at workbook level or dashboard level
    for action in root.findall(".//action"):
        a_info: dict = {
            "name": action.get("caption", action.get("name", "unnamed")),
            "type": action.get("type-v2", ""),
        }
        # Source worksheets
        sources = [s.get("worksheet", s.get("dashboard", "?")) for s in action.findall(".//source")]
        if sources:
            a_info["sources"] = sources
        # Target worksheets
        targets = [t.get("worksheet", t.get("dashboard", "?")) for t in action.findall(".//target")]
        if targets:
            a_info["targets"] = targets
        # Command (for URL actions)
        command = action.find("command")
        if command is not None:
            a_info["command"] = command.get("command", "")
        actions.append(a_info)
    return actions


def _format_visual_analysis(analysis: dict) -> str:
    """Format the visual analysis dict into readable Markdown."""
    lines = [f"# Visual Analysis: `{os.path.basename(analysis.get('filepath', ''))}`\n"]

    # Worksheets
    worksheets = analysis.get("worksheets", [])
    lines.append(f"## Worksheets ({len(worksheets)})\n")
    for ws in worksheets:
        lines.append(f"### 📊 {ws['name']}\n")

        if ws.get("datasources"):
            lines.append(f"**Datasources:** {', '.join(ws['datasources'])}")

        if ws.get("note"):
            lines.append(f"_Note: {ws['note']}_\n")
            continue

        if ws.get("rows_shelf"):
            lines.append(f"**Rows:** `{ws['rows_shelf']}`")
        if ws.get("cols_shelf"):
            lines.append(f"**Columns:** `{ws['cols_shelf']}`")
        if ws.get("pages_shelf"):
            lines.append(f"**Pages:** `{ws['pages_shelf']}`")
            
        if ws.get("title"):
            lines.append(f"**Title:** `{ws['title']}`")
            
        if ws.get("dual_axis"):
            lines.append("**Dual Axis Detected**")
            
        if ws.get("totals"):
            lines.append(f"**Totals:** {', '.join(ws['totals'])}")
            
        if ws.get("measure_names_active"):
            lines.append("**Filter [Measure Names]**: Active")
            
        marks = ws.get("mark_type", ["automatic"])
        lines.append(f"**Mark Type:** {', '.join(marks)}")

        encodings = ws.get("encodings", {})
        if encodings:
            lines.append("\n**Encodings:**")
            for enc_name, fields in encodings.items():
                if isinstance(fields, list) and fields and isinstance(fields[0], dict):
                    # Color Palettes mapping
                    palette_map = [f"`{k}` -> {v}" for item in fields for k,v in item.items()]
                    lines.append(f"- **{enc_name}:** {', '.join(palette_map)}")
                elif isinstance(fields, list):
                    lines.append(f"- **{enc_name}:** {', '.join(f'`{f}`' for f in fields)}")
            
        ref_lines = ws.get("reference_lines", [])
        if ref_lines:
            lines.append("\n**Reference Lines:**")
            for rl in ref_lines:
                lines.append(f"- {rl}")
                
        ws_format = ws.get("worksheet_formatting", [])
        if ws_format:
            lines.append("\n**Worksheet Formatting:**")
            for wf in ws_format:
                lines.append(f"- {wf}")

        filters = ws.get("filters", [])
        if filters:
            lines.append(f"\n**Filters ({len(filters)}):**")
            for f in filters:
                desc = f"- `{f['column']}` (class: {f['class']})"
                if f.get("members"):
                    desc += f" → values: {', '.join(f['members'][:5])}"
                    if len(f.get('members', [])) > 5:
                        desc += "..."
                elif f.get("member"):
                    desc += f" → {f['member']}"
                lines.append(desc)

        sorts = ws.get("sorts", [])
        if sorts:
            lines.append(f"\n**Sorts:**")
            for s in sorts:
                desc = f"- `{s['column']}` {s['direction']}"
                if s.get("using"):
                    desc += f" (by: {s['using']})"
                lines.append(desc)

        lines.append("")

        # Dashboards
    dashboards = analysis.get("dashboards", [])
    if dashboards:
        lines.append(f"## Dashboards ({len(dashboards)})\n")
        for db in dashboards:
            lines.append(f"### 📋 {db['name']}\n")
            if db.get("width") and db.get("height"):
                lines.append(f"**Size:** {db['width']} × {db['height']} (mode: {db.get('sizing_mode', '?')})")

            zones = db.get("zones", [])
            if zones:
                ws_zones = [z for z in zones if z.get("worksheet")]
                other_zones = [z for z in zones if not z.get("worksheet") and z.get("type")]

                if ws_zones:
                    lines.append(f"\n**Worksheet placements ({len(ws_zones)}):**")
                    for z in ws_zones:
                        pos = ""
                        if z.get("x") and z.get("y"):
                            pos = f" at ({z['x']},{z['y']})"
                        size = ""
                        if z.get("w") and z.get("h"):
                            size = f" [{z['w']}×{z['h']}]"
                        lines.append(f"- **{z['worksheet']}**{pos}{size} (type: {z['type']})")

                if other_zones:
                    lines.append(f"\n**Other elements ({len(other_zones)}):**")
                    for z in other_zones:
                        name_str = f"**{z.get('name', 'Unnamed')}**"
                        details = [f"type: {z.get('type')}"]
                        if z.get("content"):
                            details.append(f"text: `{z['content']}`")
                        if z.get("url"):
                            details.append(f"url: `{z['url']}`")
                        lines.append(f"- {name_str} ({', '.join(details)})")
            lines.append("")

    # Actions
    actions = analysis.get("actions", [])
    if actions:
        lines.append(f"## Actions ({len(actions)})\n")
        for a in actions:
            lines.append(f"- **{a['name']}** (type: {a.get('type', '?')})")
            if a.get("sources"):
                lines.append(f"  - Sources: {', '.join(a['sources'])}")
            if a.get("targets"):
                lines.append(f"  - Targets: {', '.join(a['targets'])}")
            if a.get("command"):
                lines.append(f"  - URL: `{a['command']}`")

    return "\n".join(lines)


@mcp.tool(
    name="tableau_analyze_visuals",
    annotations={
        "title": "Analyze Worksheet & Dashboard Visual Configuration",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_analyze_visuals(params: AnalyzeVisualsInput) -> str:
    """Analyze the visual configuration of worksheets and dashboards in a Tableau workbook.

    Returns details about each worksheet's shelf contents (rows, columns),
    mark types, visual encodings (color, size, shape, label, detail, tooltip),
    filters, sorts, and datasource dependencies. For dashboards, shows layout
    dimensions, worksheet placements with positions/sizes, and zone types.
    Also lists all workbook actions (filter, highlight, URL).

    This is a read-only analysis tool — it does not modify the workbook.

    Args:
        params: Contains filepath and optional worksheet_name/dashboard_name
            to filter the analysis to specific sheets.

    Returns:
        str: Markdown-formatted visual analysis of the workbook.
    """
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        analysis: dict = {"filepath": params.filepath}

        # --- Worksheets ---
        all_ws = root.findall(".//worksheet")
        if params.worksheet_name:
            all_ws = [ws for ws in all_ws if ws.get("name", "").lower() == params.worksheet_name.lower()]
            if not all_ws:
                available = [ws.get("name", "?") for ws in root.findall(".//worksheet")]
                return f"Worksheet '{params.worksheet_name}' not found. Available: {', '.join(available)}"

        analysis["worksheets"] = [_analyze_worksheet(ws) for ws in all_ws]

        # --- Dashboards ---
        all_db = root.findall(".//dashboard")
        if params.dashboard_name:
            all_db = [db for db in all_db if db.get("name", "").lower() == params.dashboard_name.lower()]
            if not all_db:
                available = [db.get("name", "?") for db in root.findall(".//dashboard")]
                return f"Dashboard '{params.dashboard_name}' not found. Available: {', '.join(available)}"

        analysis["dashboards"] = [_analyze_dashboard(db) for db in all_db]

        # --- Actions ---
        analysis["actions"] = _analyze_actions(root)

        return _format_visual_analysis(analysis)

    except Exception as e:
        return f"Error analyzing visuals: {type(e).__name__}: {e}"


# =============================================================================
# Tier 1: Read-Only Analysis Tools
# =============================================================================


class CustomSqlInput(BaseModel):
    """Input for listing custom SQL queries in a workbook."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v


class FieldDependenciesInput(BaseModel):
    """Input for analyzing field dependencies."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    field_name: str = Field(
        ...,
        description="Field name to trace dependencies for (e.g., 'Sales', 'Profit Ratio'). Matches against caption or internal name.",
        min_length=1,
    )

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v


class ListActionsInput(BaseModel):
    """Input for listing all workbook actions."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v


class ListFiltersInput(BaseModel):
    """Input for listing all filters in a workbook."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: Optional[str] = Field(
        default=None,
        description="Optional: filter results to a specific worksheet.",
    )

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v


class ListTooltipsInput(BaseModel):
    """Input for listing all tooltips in a workbook."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: Optional[str] = Field(
        default=None,
        description="Optional: show tooltip for a specific worksheet only.",
    )

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v


# --- Tool: List Custom SQL ---

@mcp.tool(
    name="tableau_list_custom_sql",
    annotations={
        "title": "List Custom SQL Queries",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_list_custom_sql(params: CustomSqlInput) -> str:
    """Extract and display all Custom SQL queries from datasource connections.

    Finds every <relation type='text'> element in the workbook, which represents
    a Custom SQL query used as a datasource table. Shows the datasource name,
    the relation/table alias, and the full SQL text.

    Also detects Initial SQL statements configured on connections.

    Args:
        params: Contains filepath to the workbook.

    Returns:
        str: Markdown-formatted list of all Custom SQL queries found.
    """
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        lines = [f"# Custom SQL Queries in `{os.path.basename(params.filepath)}`\n"]

        found_any = False

        for ds in root.findall(".//datasource"):
            ds_caption = ds.get("caption", ds.get("name", "unnamed"))
            ds_name = ds.get("name", "")

            if ds_name == "Parameters":
                continue

            ds_queries = []

            for rel in ds.findall(".//relation"):
                if rel.get("type") == "text" and rel.text:
                    sql_text = rel.text.strip()
                    rel_name = rel.get("name", "unnamed")
                    rel_table = rel.get("table", "")
                    ds_queries.append({
                        "name": rel_name,
                        "table": rel_table,
                        "sql": sql_text,
                    })

            for conn in ds.findall(".//connection"):
                initial_sql = conn.get("initial-sql", "")
                if initial_sql:
                    ds_queries.append({
                        "name": "(Initial SQL)",
                        "table": "",
                        "sql": initial_sql.strip(),
                    })

            if ds_queries:
                found_any = True
                lines.append(f"## Datasource: {ds_caption}\n")
                for i, q in enumerate(ds_queries, 1):
                    lines.append(f"### Query {i}: {q['name']}")
                    if q["table"]:
                        lines.append(f"**Table alias:** `{q['table']}`")
                    lines.append(f"\n```sql\n{q['sql']}\n```\n")

        if not found_any:
            lines.append("_No Custom SQL queries found. All datasources use direct table references._")

        return "\n".join(lines)

    except Exception as e:
        return f"Error listing custom SQL: {type(e).__name__}: {e}"


# --- Tool: Field Dependencies ---

@mcp.tool(
    name="tableau_get_field_dependencies",
    annotations={
        "title": "Trace Field Dependencies",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_get_field_dependencies(params: FieldDependenciesInput) -> str:
    """Analyze where a specific field is used across the entire workbook.

    Traces a field through: worksheet shelves (rows, columns), encodings
    (color, size, label, detail, tooltip), filters, sorts, calculated field
    formulas (fields that reference this field), sets, parameters, and
    dashboard actions.

    Useful for impact analysis before renaming or removing a field.

    Args:
        params: Contains filepath and field_name to trace.

    Returns:
        str: Markdown report showing everywhere the field appears.
    """
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        field = params.field_name
        field_lower = field.lower()

        lines = [f"# Field Dependencies: `{field}`\n"]
        lines.append(f"**Workbook:** `{os.path.basename(params.filepath)}`\n")

        # Build a map of internal name <-> caption for matching
        field_variants = set()
        field_variants.add(field)
        field_variants.add(field_lower)

        for ds in root.findall(".//datasource"):
            for col in ds.findall(".//column"):
                caption = col.get("caption", "")
                name = col.get("name", "")
                if caption.lower() == field_lower or name.lower() == field_lower or \
                   field_lower in name.lower() or field_lower in caption.lower():
                    field_variants.add(name)
                    field_variants.add(name.lower())
                    if caption:
                        field_variants.add(caption)
                        field_variants.add(caption.lower())
                    if name.startswith("[") and name.endswith("]"):
                        field_variants.add(name[1:-1])
                        field_variants.add(name[1:-1].lower())

        def _text_contains_field(text: str) -> bool:
            if not text:
                return False
            text_lower = text.lower()
            for v in field_variants:
                if v.lower() in text_lower:
                    return True
            return False

        # --- Worksheets ---
        ws_refs = []
        for ws in root.findall(".//worksheet"):
            ws_name = ws.get("name", "unnamed")
            usages = []

            table = ws.find(".//table")
            if table is None:
                continue

            rows = table.find("rows")
            if rows is not None and rows.text and _text_contains_field(rows.text):
                usages.append("Rows shelf")
            cols = table.find("cols")
            if cols is not None and cols.text and _text_contains_field(cols.text):
                usages.append("Columns shelf")
            pages = table.find("pages")
            if pages is not None and pages.text and _text_contains_field(pages.text):
                usages.append("Pages shelf")

            for enc_name in ("color", "size", "shape", "label", "detail", "tooltip", "path"):
                for enc in table.findall(f".//{enc_name}"):
                    col_attr = enc.get("column", "")
                    if _text_contains_field(col_attr):
                        usages.append(f"{enc_name.capitalize()} encoding")
                        break
                    for child in enc.iter():
                        for attr_val in child.attrib.values():
                            if _text_contains_field(attr_val):
                                usages.append(f"{enc_name.capitalize()} encoding")
                                break

            for filt in table.findall(".//filter"):
                col_attr = filt.get("column", "")
                if _text_contains_field(col_attr):
                    usages.append("Filter")

            for sort in table.findall(".//sort"):
                if _text_contains_field(sort.get("column", "")) or _text_contains_field(sort.get("using", "")):
                    usages.append("Sort")

            if usages:
                usages = list(dict.fromkeys(usages))
                ws_refs.append((ws_name, usages))

        if ws_refs:
            lines.append("## Worksheet Usage\n")
            for ws_name, usages in ws_refs:
                lines.append(f"- **{ws_name}:** {', '.join(usages)}")
            lines.append("")

        # --- Calculated fields that reference this field ---
        calc_refs = []
        for ds in root.findall(".//datasource"):
            ds_caption = ds.get("caption", ds.get("name", ""))
            if ds.get("name") == "Parameters":
                continue
            for col in ds.findall(".//column"):
                calc = col.find("calculation")
                formula = ""
                if calc is not None:
                    formula = calc.get("formula", "")
                elif col.get("calculation"):
                    formula = col.get("calculation", "")
                if formula and _text_contains_field(formula):
                    calc_name = col.get("caption", col.get("name", "?"))
                    if calc_name.lower() != field_lower:
                        calc_refs.append((ds_caption, calc_name, formula.strip()))

        if calc_refs:
            lines.append("## Referenced in Calculated Fields\n")
            for ds_cap, calc_name, formula in calc_refs:
                lines.append(f"- **{calc_name}** ({ds_cap})")
                lines.append(f"  `{formula[:200]}{'...' if len(formula) > 200 else ''}`")
            lines.append("")

        # --- Sets referencing this field ---
        set_refs = []
        for ds in root.findall(".//datasource"):
            ds_caption = ds.get("caption", ds.get("name", ""))
            for group in ds.findall(".//group"):
                for gf in group.iter():
                    for attr_val in gf.attrib.values():
                        if _text_contains_field(attr_val):
                            set_refs.append((ds_caption, group.get("caption", group.get("name", "?"))))
                            break

        if set_refs:
            lines.append("## Referenced in Sets/Groups\n")
            for ds_cap, set_name in set_refs:
                lines.append(f"- **{set_name}** ({ds_cap})")
            lines.append("")

        # --- Actions referencing this field ---
        action_refs = []
        for action in root.findall(".//action"):
            for elem in action.iter():
                for attr_val in elem.attrib.values():
                    if _text_contains_field(attr_val):
                        action_refs.append(action.get("caption", action.get("name", "?")))
                        break

        if action_refs:
            lines.append("## Referenced in Actions\n")
            for a_name in dict.fromkeys(action_refs):
                lines.append(f"- **{a_name}**")
            lines.append("")

        total = len(ws_refs) + len(calc_refs) + len(set_refs) + len(action_refs)
        if total == 0:
            lines.append("_No references found for this field. It may be unused, or the name may not match exactly._\n")
            lines.append("**Tip:** Try using the internal Tableau name (e.g., `[Field Name]`) or check spelling.")
        else:
            lines.append(f"---\n**Total references:** {total} locations")

        return "\n".join(lines)

    except Exception as e:
        return f"Error tracing dependencies: {type(e).__name__}: {e}"


# --- Tool: List Actions (Detailed) ---

@mcp.tool(
    name="tableau_list_actions",
    annotations={
        "title": "List All Dashboard Actions",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_list_actions(params: ListActionsInput) -> str:
    """List all actions in a Tableau workbook with full details.

    Shows filter actions, highlight actions, URL actions, go-to-sheet actions,
    and parameter actions. For each action displays: name, type, activation
    (hover/select/menu), source and target worksheets/dashboards, and field
    mappings or URL templates.

    Args:
        params: Contains filepath to the workbook.

    Returns:
        str: Markdown-formatted list of all actions with details.
    """
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        lines = [f"# Actions in `{os.path.basename(params.filepath)}`\n"]

        all_actions = root.findall(".//action")
        if not all_actions:
            return "No actions found in this workbook."

        for i, action in enumerate(all_actions, 1):
            name = action.get("caption", action.get("name", f"Action {i}"))
            action_type = action.get("type-v2", action.get("type", "unknown"))

            type_map = {
                "filter": "Filter",
                "highlight": "Highlight",
                "url": "URL",
                "viz": "Go to Sheet",
                "parameter": "Change Parameter",
            }
            readable_type = type_map.get(action_type.lower(), action_type)

            lines.append(f"## {i}. {name}")
            lines.append(f"**Type:** {readable_type}")

            activation = action.get("activation", "")
            act_map = {"on-select": "On Select", "on-hover": "On Hover", "on-menu": "On Menu"}
            if activation:
                lines.append(f"**Activation:** {act_map.get(activation, activation)}")

            sources = action.findall(".//source")
            if sources:
                src_list = []
                for s in sources:
                    ws = s.get("worksheet", "")
                    db = s.get("dashboard", "")
                    if ws:
                        src_list.append(ws)
                    elif db:
                        src_list.append(f"[Dashboard] {db}")
                if src_list:
                    lines.append(f"**Source:** {', '.join(src_list)}")

            targets = action.findall(".//target")
            if targets:
                tgt_list = []
                for t in targets:
                    ws = t.get("worksheet", "")
                    db = t.get("dashboard", "")
                    if ws:
                        tgt_list.append(ws)
                    elif db:
                        tgt_list.append(f"[Dashboard] {db}")
                if tgt_list:
                    lines.append(f"**Target:** {', '.join(tgt_list)}")

            field_maps = action.findall(".//link")
            if field_maps:
                lines.append("**Field Mappings:**")
                for fm in field_maps:
                    src_field = fm.get("srcfield", fm.get("source", "?"))
                    dst_field = fm.get("dstfield", fm.get("target", "?"))
                    lines.append(f"  - `{src_field}` → `{dst_field}`")

            command = action.find("command")
            if command is not None:
                url = command.get("command", "")
                if url:
                    lines.append(f"**URL:** `{url}`")

            clearing = action.get("clearing", "")
            if clearing:
                clear_map = {
                    "SA_CLEAR_ON_NEW": "Clear on new selection",
                    "SA_KEEP": "Keep selection",
                    "SA_CLEAR": "Clear all",
                }
                lines.append(f"**Clearing:** {clear_map.get(clearing, clearing)}")

            lines.append("")

        lines.append(f"**Total actions:** {len(all_actions)}")
        return "\n".join(lines)

    except Exception as e:
        return f"Error listing actions: {type(e).__name__}: {e}"


# --- Tool: List Filters (Comprehensive) ---

def _parse_filter_element(filt: etree._Element) -> dict:
    """Parse a <filter> element into a readable dict."""
    info: dict = {
        "column": filt.get("column", "?"),
        "class": filt.get("class", "?"),
    }

    details_parts = []

    gf = filt.find("groupfilter")
    if gf is not None:
        func = gf.get("function", "")
        if func == "member":
            details_parts.append(f"Single value: `{gf.get('member', '?')}`")
        elif func == "union":
            members = []
            for sub_gf in gf.findall("groupfilter"):
                m = sub_gf.get("member")
                if m:
                    members.append(m)
            if members:
                shown = members[:10]
                details_parts.append(f"Include ({len(members)} values): {', '.join(f'`{m}`' for m in shown)}")
                if len(members) > 10:
                    details_parts.append(f"  _...and {len(members) - 10} more_")
        elif func == "level-members":
            level = gf.get("level", "?")
            details_parts.append(f"All members of level: `{level}`")
        elif func == "except":
            inner = gf.findall("groupfilter")
            excluded = []
            for ig in inner:
                if ig.get("function") == "union":
                    for sub in ig.findall("groupfilter"):
                        m = sub.get("member")
                        if m:
                            excluded.append(m)
                elif ig.get("member"):
                    excluded.append(ig.get("member"))
            if excluded:
                details_parts.append(f"Exclude ({len(excluded)} values): {', '.join(f'`{m}`' for m in excluded[:10])}")
        elif func:
            details_parts.append(f"Function: `{func}`")

    min_elem = filt.find("min")
    max_elem = filt.find("max")
    if min_elem is not None or max_elem is not None:
        min_val = min_elem.text if min_elem is not None and min_elem.text else "?"
        max_val = max_elem.text if max_elem is not None and max_elem.text else "?"
        details_parts.append(f"Range: {min_val} to {max_val}")

    if filt.get("class") == "relative-date":
        period = filt.get("period-type", "?")
        anchor = filt.get("anchor-type", "?")
        count = filt.get("count", "?")
        details_parts.append(f"Relative date: last {count} {period} (anchor: {anchor})")

    include_null = filt.get("include-null", "")
    if include_null:
        details_parts.append(f"Include nulls: {include_null}")

    info["details"] = "\n  - ".join(details_parts) if details_parts else ""
    return info


@mcp.tool(
    name="tableau_list_filters",
    annotations={
        "title": "List All Filters",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_list_filters(params: ListFiltersInput) -> str:
    """List all filters across worksheets and datasources in a workbook.

    Shows worksheet-level filters (quick filters, categorical, range, relative
    date, etc.) and datasource-level filters. For each filter displays the
    field, filter type, and current values/settings.

    Args:
        params: Contains filepath and optional worksheet_name to narrow scope.

    Returns:
        str: Markdown-formatted list of all filters with their configurations.
    """
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        lines = [f"# Filters in `{os.path.basename(params.filepath)}`\n"]

        # --- Datasource-level filters ---
        ds_filters = []
        for ds in root.findall(".//datasource"):
            ds_name = ds.get("name", "")
            if ds_name == "Parameters":
                continue
            ds_caption = ds.get("caption", ds_name)
            for filt in ds.findall("./filter"):
                ds_filters.append((ds_caption, filt))

        if ds_filters:
            lines.append("## Datasource-Level Filters\n")
            for ds_cap, filt in ds_filters:
                f_info = _parse_filter_element(filt)
                lines.append(f"- **{f_info['column']}** ({ds_cap})")
                lines.append(f"  - Type: {f_info['class']}")
                if f_info.get("details"):
                    lines.append(f"  - {f_info['details']}")
            lines.append("")

        # --- Worksheet-level filters ---
        worksheets = root.findall(".//worksheet")
        if params.worksheet_name:
            worksheets = [ws for ws in worksheets if ws.get("name", "").lower() == params.worksheet_name.lower()]
            if not worksheets:
                available = [ws.get("name", "?") for ws in root.findall(".//worksheet")]
                return f"Worksheet '{params.worksheet_name}' not found. Available: {', '.join(available)}"

        ws_with_filters = False
        for ws in worksheets:
            ws_name = ws.get("name", "unnamed")
            table = ws.find(".//table")
            if table is None:
                continue

            filters = table.findall(".//filter")
            if not filters:
                continue

            ws_with_filters = True
            lines.append(f"## Worksheet: {ws_name} ({len(filters)} filters)\n")

            for filt in filters:
                f_info = _parse_filter_element(filt)
                lines.append(f"### `{f_info['column']}`")
                lines.append(f"- **Type:** {f_info['class']}")
                if f_info.get("details"):
                    lines.append(f"- {f_info['details']}")
                lines.append("")

        if not ws_with_filters and not ds_filters:
            lines.append("_No filters found in this workbook._")

        return "\n".join(lines)

    except Exception as e:
        return f"Error listing filters: {type(e).__name__}: {e}"


# --- Tool: List Tooltips ---

def _extract_tooltip_text(elem: etree._Element) -> str:
    """Recursively extract text from a formatted-text or run element."""
    parts = []
    if elem.text:
        parts.append(elem.text)
    for child in elem:
        parts.append(_extract_tooltip_text(child))
        if child.tail:
            parts.append(child.tail)
    return "".join(parts)


@mcp.tool(
    name="tableau_list_tooltips",
    annotations={
        "title": "List All Worksheet Tooltips",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_list_tooltips(params: ListTooltipsInput) -> str:
    """Extract and display tooltip configurations for all worksheets.

    Shows the tooltip text content for each worksheet, including field
    references (e.g., <[Sales]>), HTML formatting, and whether the tooltip
    is customized or uses Tableau's default (automatic) tooltip.

    Also detects Viz in Tooltip configurations where a worksheet is
    embedded inside another worksheet's tooltip.

    Args:
        params: Contains filepath and optional worksheet_name.

    Returns:
        str: Markdown-formatted list of all tooltips.
    """
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        lines = [f"# Tooltips in `{os.path.basename(params.filepath)}`\n"]

        worksheets = root.findall(".//worksheet")
        if params.worksheet_name:
            worksheets = [ws for ws in worksheets if ws.get("name", "").lower() == params.worksheet_name.lower()]
            if not worksheets:
                available = [ws.get("name", "?") for ws in root.findall(".//worksheet")]
                return f"Worksheet '{params.worksheet_name}' not found. Available: {', '.join(available)}"

        for ws in worksheets:
            ws_name = ws.get("name", "unnamed")
            lines.append(f"## {ws_name}\n")

            # Look for customized-tooltip in multiple locations
            tooltip_found = False

            # Path 1: <table><pane><customized-tooltip>
            for ct in ws.findall(".//customized-tooltip"):
                tooltip_found = True
                formatted = ct.find("formatted-text")
                if formatted is not None:
                    text = _extract_tooltip_text(formatted)
                    if text.strip():
                        lines.append(f"**Customized tooltip:**\n```\n{text.strip()}\n```\n")
                    else:
                        lines.append("**Customized tooltip:** _(empty)_\n")

                    # Check for Viz in Tooltip references
                    for run in formatted.findall(".//run"):
                        viz_ref = run.get("vizref", "")
                        if viz_ref:
                            lines.append(f"**Viz in Tooltip:** Embeds worksheet `{viz_ref}`\n")
                else:
                    lines.append("**Customized tooltip:** _(no formatted text)_\n")
                break  # Only first customized-tooltip per worksheet

            # Path 2: Check tooltip encoding attributes
            if not tooltip_found:
                for enc in ws.findall(".//tooltip"):
                    formatted = enc.find("formatted-text")
                    if formatted is not None:
                        text = _extract_tooltip_text(formatted)
                        if text.strip():
                            tooltip_found = True
                            lines.append(f"**Tooltip encoding:**\n```\n{text.strip()}\n```\n")
                        break

            # Path 3: Check for tooltip style attributes
            if not tooltip_found:
                table = ws.find(".//table")
                if table is not None:
                    # Check if tooltip is responsive/auto
                    tooltip_style = None
                    for style in ws.findall(".//style-rule"):
                        element = style.get("element", "")
                        if "tooltip" in element.lower():
                            tooltip_style = element
                            break

                    if tooltip_style:
                        lines.append(f"**Tooltip style:** `{tooltip_style}` (default/automatic)\n")
                    else:
                        lines.append("**Default tooltip** _(automatic — Tableau generates from visible fields)_\n")
                else:
                    lines.append("**No table/view** _(tooltip not applicable)_\n")

        return "\n".join(lines)

    except Exception as e:
        return f"Error listing tooltips: {type(e).__name__}: {e}"


# =============================================================================
# Tier 2: Safe Write Tools
# =============================================================================


class AddActionInput(BaseModel):
    """Input for adding a dashboard action."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    dashboard_name: str = Field(..., description="Dashboard to add the action to", min_length=1)
    action_name: str = Field(..., description="Display name for the action", min_length=1, max_length=200)
    action_type: str = Field(
        ...,
        description="Type of action: 'filter', 'highlight', or 'url'",
    )
    source_worksheets: List[str] = Field(
        ...,
        description="List of source worksheet names that trigger the action",
        min_length=1,
    )
    target_worksheets: Optional[List[str]] = Field(
        default=None,
        description="List of target worksheet names affected by the action (required for filter/highlight)",
    )
    activation: str = Field(
        default="on-select",
        description="When the action triggers: 'on-select', 'on-hover', or 'on-menu'",
    )
    url: Optional[str] = Field(
        default=None,
        description="URL template for URL actions (e.g., 'https://example.com/<Category>')",
    )
    field_mappings: Optional[dict] = Field(
        default=None,
        description="Field mappings for filter actions: {'source_field': 'target_field'}. Omit for 'All Fields'.",
    )

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v

    @field_validator("action_type")
    @classmethod
    def validate_action_type(cls, v: str) -> str:
        allowed = {"filter", "highlight", "url"}
        if v not in allowed:
            raise ValueError(f"action_type must be one of: {', '.join(sorted(allowed))}")
        return v

    @field_validator("activation")
    @classmethod
    def validate_activation(cls, v: str) -> str:
        allowed = {"on-select", "on-hover", "on-menu"}
        if v not in allowed:
            raise ValueError(f"activation must be one of: {', '.join(sorted(allowed))}")
        return v


class RemoveActionInput(BaseModel):
    """Input for removing an action."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    action_name: str = Field(..., description="Name (caption) of the action to remove", min_length=1)

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v


class RenameWorksheetInput(BaseModel):
    """Input for renaming a worksheet."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    old_name: str = Field(..., description="Current name of the worksheet", min_length=1)
    new_name: str = Field(..., description="New name for the worksheet", min_length=1, max_length=200)

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v


class SetTooltipInput(BaseModel):
    """Input for setting a worksheet tooltip."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name of the worksheet to set tooltip for", min_length=1)
    tooltip_lines: List[dict] = Field(
        ...,
        description=(
            "List of tooltip line objects. Each line is a dict with 'segments' (list of text segments). "
            "Each segment is a dict with 'text' (string) and optional formatting: "
            "'bold' (bool), 'fontcolor' ('#hex'), 'fontname' (string), 'fontsize' (string). "
            "Use field references like '<[datasource].[field]>' or simple '<FieldName>' which will be auto-resolved. "
            "Example: [{'segments': [{'text': 'Sales: ', 'bold': true, 'fontcolor': '#787878'}, {'text': '<[Sales]>', 'fontname': 'Tableau Bold'}]}]"
        ),
    )

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v

# --- Tier 4: Phase 2 God Mode Write Tools ---

class AddTotalsInput(BaseModel):
    """Input for safely injecting Grand Totals into a worksheet."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name of the worksheet to add totals to", min_length=1)
    row_totals: bool = Field(default=False, description="Whether to show Grand Totals for rows")
    col_totals: bool = Field(default=False, description="Whether to show Grand Totals for columns")

class BuildLayoutTreeInput(BaseModel):
    """Input for building a hierarchical dashboard layout tree."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    dashboard_name: str = Field(..., description="Name of the dashboard to rebuild", min_length=1)
    layout_tree: dict = Field(
        ..., 
        description=(
            "A dictionary representing the root container. "
            "Example: {'type': 'vert', 'children': [{'type': 'worksheet', 'name': 'Sales'}, {'type': 'filter', 'name': 'Region'}]}"
        )
    )

class CreateComboChartInput(BaseModel):
    """Input for creating a dual-axis combo chart."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name of the new combo chart worksheet", min_length=1)
    datasource_name: Optional[str] = Field(default=None)
    dimensions: List[str] = Field(..., description="List of dimension fields for the columns shelf (e.g., ['Order Date'])")
    measure_1: str = Field(..., description="First measure field (e.g., 'Sales')")
    measure_1_mark: str = Field(default="Bar", description="Mark type for first measure (e.g., 'Bar', 'Line')")
    measure_1_color: Optional[str] = Field(default=None, description="Hex color for first measure")
    measure_2: str = Field(..., description="Second measure field (e.g., 'Profit')")
    measure_2_mark: str = Field(default="Line", description="Mark type for second measure")
    measure_2_color: Optional[str] = Field(default=None, description="Hex color for second measure")
    synchronize_axes: bool = Field(default=True, description="Whether to synchronize the two measure axes")

class ApplyThemeInput(BaseModel):
    """Input for applying a comprehensive visual theme to worksheets and dashboards.

    This tool safely injects DTD-compliant style-rules into Tableau XML,
    handling backgrounds, text colors, borders, gridlines, row banding, and
    mark colors across all (or selected) worksheets.  It first *strips* any
    pre-existing background-color / band-color / color format attrs so they
    don't override the new theme.
    """
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    theme_name: str = Field(..., description="Human-readable label for the theme (e.g. 'FinTech Dark')")
    worksheet_names: Optional[List[str]] = Field(
        default=None,
        description="Worksheets to style. If None, applies to ALL worksheets.",
    )
    dashboard_name: Optional[str] = Field(
        default=None,
        description="Dashboard whose background should be set. If None, skipped.",
    )

    # -- Colours --
    background_color: Optional[str] = Field(
        default=None,
        description="Worksheet/pane/cell background (#hex, e.g. '#0B0D17'). Use #AARRGGBB for transparency.",
    )
    text_color: Optional[str] = Field(
        default=None,
        description="Default text colour for data cells/labels (#hex, e.g. '#CCCCCC').",
    )
    header_font_color: Optional[str] = Field(
        default=None,
        description="Header text colour (#hex, e.g. '#FFFFFF').",
    )
    dashboard_background_color: Optional[str] = Field(
        default=None,
        description="Dashboard outer background (#hex, e.g. '#15151A').",
    )

    # -- Fonts --
    font_family: Optional[str] = Field(
        default=None,
        description="Global font family (e.g. 'Tableau Bold', 'Inter').",
    )
    header_font_family: Optional[str] = Field(
        default=None,
        description="Header-specific font family override.",
    )

    # -- Borders & gridlines --
    border_color: Optional[str] = Field(
        default=None,
        description="Border/gridline colour, or '#00000000' to hide (#hex).",
    )
    hide_gridlines: bool = Field(
        default=False,
        description="If True, removes all gridlines / zeroline / dropline / refline / table-div strokes.",
    )

    # -- Row banding --
    row_band_color: Optional[str] = Field(
        default=None,
        description="Alternating row band colour for crosstabs (#hex, e.g. '#151828').",
    )

    # -- Mark colours --
    mark_color: Optional[str] = Field(
        default=None,
        description="Default mark colour (#hex, e.g. '#00D2D3').",
    )
    mark_palette: Optional[str] = Field(
        default=None,
        description="Categorical colour palette name to assign to colour encodings.",
    )


class CreateWorksheetInput(BaseModel):
    """Input for creating a new worksheet."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name for the new worksheet", min_length=1)
    datasource_name: str = Field(
        None,
        description="Datasource name. If omitted and only one datasource exists, it is used automatically.",
    )
    rows: List[str] = Field(
        default_factory=list,
        description=(
            "Fields for the Rows shelf. Use display names ('Sales', 'Category') or "
            "qualified refs ('[sum:Sales:qk]'). Nesting: ['Region', 'Category'] puts Region / Category."
        ),
    )
    cols: List[str] = Field(
        default_factory=list,
        description=(
            "Fields for the Columns shelf. Same format as rows."
        ),
    )
    mark_type: str = Field(
        "Automatic",
        description="Mark type: Automatic, Bar, Line, Area, Circle, Square, Shape, Pie, Gantt Bar, Text, Map",
    )
    color: str = Field(None, description="Field name for Color encoding (e.g., 'Profit Ratio')")
    size: str = Field(None, description="Field name for Size encoding (e.g., 'Sales')")
    label: str = Field(None, description="Field name for Label/Text encoding")
    detail: List[str] = Field(
        default_factory=list,
        description="Field names for Detail / Level of Detail encoding",
    )
    title: str = Field(None, description="Worksheet title text")
    hidden: bool = Field(True, description="Whether the window is hidden (used in dashboards). Default True.")

    @field_validator("filepath")
    @classmethod
    def validate_filepath(cls, v: str) -> str:
        if not v.endswith((".twb", ".twbx")):
            raise ValueError("File must be a .twb or .twbx file")
        return v


# --- Tool: Add Action ---

@mcp.tool(
    name="tableau_add_action",
    annotations={
        "title": "Add a Dashboard Action",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": False,
        "openWorldHint": False,
    },
)
async def tableau_add_action(params: AddActionInput) -> str:
    """Add a filter, highlight, or URL action to a dashboard.

    Creates action XML matching Tableau's internal schema:
      <action caption="..." name="[ActionN_GUID]">
        <activation auto-clear="true" type="on-select|on-hover"/>
        <source dashboard="..." type="sheet" worksheet="..."/>
        <link .../> (optional, for filter field mappings)
        <command command="tsc:tsl-filter|tsc:brush">
          <param name="target" value="DashboardName"/>
          <param name="special-fields" value="all"/> (or field-captions/exclude)
        </command>
      </action>

    Call tableau_save_workbook afterwards to persist.

    Args:
        params: Contains filepath, dashboard_name, action_name, action_type,
            source/target worksheets, activation mode, and optional field
            mappings or URL template.

    Returns:
        str: Confirmation with action details.
    """
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        # Validate dashboard exists
        target_db = None
        db_name_actual = None
        for db in root.findall(".//dashboard"):
            if db.get("name", "").lower() == params.dashboard_name.lower():
                target_db = db
                db_name_actual = db.get("name", "")
                break
        if target_db is None:
            available = [db.get("name", "?") for db in root.findall(".//dashboard")]
            return f"Dashboard '{params.dashboard_name}' not found. Available: {', '.join(available)}"

        # Validate source worksheets exist
        existing_ws = {ws.get("name", "").lower(): ws.get("name", "") for ws in root.findall(".//worksheet")}
        source_ws_actual = []
        for src in params.source_worksheets:
            if src.lower() not in existing_ws:
                return f"Source worksheet '{src}' not found. Available: {', '.join(existing_ws.values())}"
            source_ws_actual.append(existing_ws[src.lower()])

        target_ws_actual = []
        if params.action_type in ("filter", "highlight"):
            if not params.target_worksheets:
                return f"target_worksheets is required for {params.action_type} actions."
            for tgt in params.target_worksheets:
                if tgt.lower() not in existing_ws:
                    return f"Target worksheet '{tgt}' not found. Available: {', '.join(existing_ws.values())}"
                target_ws_actual.append(existing_ws[tgt.lower()])

        # Check for duplicate action name
        for existing_action in root.findall(".//action"):
            if existing_action.get("caption", "").lower() == params.action_name.lower():
                return f"Error: An action named '{params.action_name}' already exists."

        # Find or create <actions> element
        actions_elem = root.find("actions")
        if actions_elem is None:
            actions_elem = etree.SubElement(root, "actions")

        # Generate unique action name in Tableau's bracket format: [ActionN_GUID]
        guid = uuid.uuid4().hex.upper()
        existing_nums = []
        for a in root.findall(".//action"):
            n = a.get("name", "")
            if n.startswith("[Action"):
                try:
                    num = int(n.split("_")[0].replace("[Action", ""))
                    existing_nums.append(num)
                except (ValueError, IndexError):
                    pass
        next_num = max(existing_nums, default=0) + 1
        internal_name = f"[Action{next_num}_{guid}]"

        # Build action element with correct schema
        action = etree.SubElement(actions_elem, "action")
        action.set("caption", params.action_name)
        action.set("name", internal_name)

        # Child 1: <activation>
        activation_elem = etree.SubElement(action, "activation")
        activation_elem.set("auto-clear", "true")
        activation_elem.set("type", params.activation)

        # Determine command type and build structure
        if params.action_type == "filter":
            # Child 2: <source> — one per source worksheet
            for src_ws in source_ws_actual:
                source_elem = etree.SubElement(action, "source")
                source_elem.set("dashboard", db_name_actual)
                source_elem.set("type", "sheet")
                source_elem.set("worksheet", src_ws)

            # Child 3 (optional): <link> for field mappings
            # (complex filter links are typically generated by Tableau UI)

            # Child 4: <command>
            command_elem = etree.SubElement(action, "command")
            command_elem.set("command", "tsc:tsl-filter")

            # Determine exclude list (all worksheets in dashboard minus targets)
            all_dashboard_ws = set()
            for zone in target_db.findall(".//zone"):
                zn = zone.get("name", "")
                if zn:
                    all_dashboard_ws.add(zn)
            exclude_ws = sorted(all_dashboard_ws - set(target_ws_actual) - set(source_ws_actual))
            if exclude_ws:
                exclude_param = etree.SubElement(command_elem, "param")
                exclude_param.set("name", "exclude")
                exclude_param.set("value", ",".join(exclude_ws))

            if params.field_mappings:
                # Use field-captions param
                captions = etree.SubElement(command_elem, "param")
                captions.set("name", "field-captions")
                captions.set("value", ",".join(params.field_mappings.keys()))
            else:
                # Default: all fields
                special = etree.SubElement(command_elem, "param")
                special.set("name", "special-fields")
                special.set("value", "all")

            target_param = etree.SubElement(command_elem, "param")
            target_param.set("name", "target")
            target_param.set("value", db_name_actual)

        elif params.action_type == "highlight":
            # Highlight actions use tsc:brush command
            # <source> — can specify dashboard-level or worksheet-level
            if len(source_ws_actual) == 1:
                source_elem = etree.SubElement(action, "source")
                source_elem.set("dashboard", db_name_actual)
                source_elem.set("type", "sheet")
                source_elem.set("worksheet", source_ws_actual[0])
            else:
                # Multiple sources: use dashboard-level source with exclude-sheet
                source_elem = etree.SubElement(action, "source")
                source_elem.set("dashboard", db_name_actual)
                source_elem.set("type", "sheet")

            # <command>
            command_elem = etree.SubElement(action, "command")
            command_elem.set("command", "tsc:brush")

            # Determine exclude list (worksheets NOT targeted)
            all_dashboard_ws = set()
            for zone in target_db.findall(".//zone"):
                zn = zone.get("name", "")
                if zn:
                    all_dashboard_ws.add(zn)
            exclude_ws = sorted(all_dashboard_ws - set(target_ws_actual) - set(source_ws_actual))
            if exclude_ws:
                exclude_param = etree.SubElement(command_elem, "param")
                exclude_param.set("name", "exclude")
                exclude_param.set("value", ",".join(exclude_ws))

            # Use special-fields=all by default
            special = etree.SubElement(command_elem, "param")
            special.set("name", "special-fields")
            special.set("value", "all")

            target_param = etree.SubElement(command_elem, "param")
            target_param.set("name", "target")
            target_param.set("value", db_name_actual)

        elif params.action_type == "url":
            if not params.url:
                return "Error: 'url' is required for URL actions."

            for src_ws in source_ws_actual:
                source_elem = etree.SubElement(action, "source")
                source_elem.set("dashboard", db_name_actual)
                source_elem.set("type", "sheet")
                source_elem.set("worksheet", src_ws)

            command_elem = etree.SubElement(action, "command")
            command_elem.set("command", "tsc:tsl-navigate")
            url_param = etree.SubElement(command_elem, "param")
            url_param.set("name", "url")
            url_param.set("value", params.url)
            target_param = etree.SubElement(command_elem, "param")
            target_param.set("name", "target")
            target_param.set("value", "new")

        else:
            return f"Error: Unknown action_type '{params.action_type}'. Use 'filter', 'highlight', or 'url'."

        _workbook_cache[os.path.expanduser(params.filepath)] = tree

        result = (
            f"Successfully added {params.action_type} action:\n\n"
            f"- **Name:** {params.action_name}\n"
            f"- **Internal ID:** `{internal_name}`\n"
            f"- **Type:** {params.action_type}\n"
            f"- **Activation:** {params.activation}\n"
            f"- **Sources:** {', '.join(source_ws_actual)}\n"
        )
        if target_ws_actual:
            result += f"- **Targets:** {', '.join(target_ws_actual)}\n"
        if params.url:
            result += f"- **URL:** `{params.url}`\n"
        if params.field_mappings:
            result += f"- **Field mappings:** {len(params.field_mappings)} mappings\n"
        result += "\n**Important:** Call `tableau_save_workbook` to persist this change."
        return result

    except Exception as e:
        return f"Error adding action: {type(e).__name__}: {e}"


# --- Tool: Remove Action ---

@mcp.tool(
    name="tableau_remove_action",
    annotations={
        "title": "Remove a Dashboard Action",
        "readOnlyHint": False,
        "destructiveHint": True,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_remove_action(params: RemoveActionInput) -> str:
    """Remove an action from the workbook by name.

    Searches all <action> elements and removes the one matching the given name.
    Call tableau_save_workbook afterwards to persist.

    Args:
        params: Contains filepath and action_name.

    Returns:
        str: Confirmation or error if action not found.
    """
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        for actions_parent in [root] + list(root.findall(".//dashboard")):
            actions_elem = actions_parent.find("actions")
            if actions_elem is None:
                continue
            for action in actions_elem.findall("action"):
                caption = action.get("caption", action.get("name", ""))
                if caption.lower() == params.action_name.lower():
                    actions_elem.remove(action)
                    _workbook_cache[os.path.expanduser(params.filepath)] = tree
                    return (
                        f"Successfully removed action '{caption}'.\n\n"
                        f"**Important:** Call `tableau_save_workbook` to persist this change."
                    )

        available = []
        for action in root.findall(".//action"):
            available.append(action.get("caption", action.get("name", "?")))
        return f"Action '{params.action_name}' not found. Available: {', '.join(available) if available else '(none)'}"

    except Exception as e:
        return f"Error removing action: {type(e).__name__}: {e}"



# --- Tool: Rename Worksheet ---

@mcp.tool(
    name="tableau_rename_worksheet",
    annotations={
        "title": "Rename a Worksheet",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": False,
    },
)
async def tableau_rename_worksheet(params: RenameWorksheetInput) -> str:
    """Rename a worksheet and update all references throughout the workbook.

    Updates the worksheet name and finds all places that reference it:
    dashboard zones, actions (source/target), and window elements. This
    ensures the workbook remains consistent after the rename.

    Call tableau_save_workbook afterwards to persist.

    Args:
        params: Contains filepath, old_name, and new_name.

    Returns:
        str: Confirmation with count of updated references.
    """
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        old_name = params.old_name
        new_name = params.new_name

        target_ws = None
        for ws in root.findall(".//worksheet"):
            if ws.get("name", "") == old_name:
                target_ws = ws
                break
        if target_ws is None:
            for ws in root.findall(".//worksheet"):
                if ws.get("name", "").lower() == old_name.lower():
                    target_ws = ws
                    old_name = ws.get("name", "")
                    break
        if target_ws is None:
            available = [ws.get("name", "?") for ws in root.findall(".//worksheet")]
            return f"Worksheet '{old_name}' not found. Available: {', '.join(available)}"

        for ws in root.findall(".//worksheet"):
            if ws.get("name", "").lower() == new_name.lower() and ws is not target_ws:
                return f"Error: A worksheet named '{new_name}' already exists."

        ref_count = 0

        target_ws.set("name", new_name)
        ref_count += 1

        for zone in root.findall(".//zone"):
            if zone.get("name") == old_name:
                zone.set("name", new_name)
                ref_count += 1
            if zone.get("param") == old_name:
                zone.set("param", new_name)
                ref_count += 1

        for action in root.findall(".//action"):
            for source in action.findall(".//source"):
                if source.get("worksheet") == old_name:
                    source.set("worksheet", new_name)
                    ref_count += 1
            for target in action.findall(".//target"):
                if target.get("worksheet") == old_name:
                    target.set("worksheet", new_name)
                    ref_count += 1

        for window in root.findall(".//window"):
            if window.get("name") == old_name:
                window.set("name", new_name)
                ref_count += 1
            for viewpoint in window.findall(".//viewpoint"):
                if viewpoint.get("name") == old_name:
                    viewpoint.set("name", new_name)
                    ref_count += 1

        _workbook_cache[os.path.expanduser(params.filepath)] = tree

        return (
            f"Successfully renamed worksheet '{old_name}' → '{new_name}'.\n\n"
            f"**Updated {ref_count} references** across the workbook "
            f"(worksheet element, dashboard zones, actions, windows).\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist this change."
        )

    except Exception as e:
        return f"Error renaming worksheet: {type(e).__name__}: {e}"


# --- Tool: Set Tooltip ---

def _resolve_field_ref(simple_name: str, root) -> str:
    """Resolve a simple field name like '<FieldName>' to fully-qualified Tableau reference.

    Searches datasource columns for matching captions or internal names.
    Returns the fully-qualified form with proper qualifiers like:
      '<[datasource].[none:FIELD:nk]>'  for dimensions (nominal)
      '<[datasource].[none:FIELD:ok]>'  for dimensions (ordinal)
      '<[datasource].[sum:FIELD:qk]>'   for measures
      '<[datasource].[usr:FIELD:qk]>'   for calculated measures

    Qualifier key:
      none = no aggregation (dimension)
      sum  = SUM aggregation (native measure)
      usr  = user calculation (calculated field)
      nk   = nominal key, ok = ordinal key, qk = quantitative key
    """
    # Already fully qualified with qualifier?
    if simple_name.startswith("<[") and "].[" in simple_name:
        return simple_name

    # Strip < > for matching
    clean = simple_name.strip("<>").strip()
    if not clean:
        return simple_name

    # Search all datasources for a matching field
    # Priority: caption match first, then internal name match
    for ds in root.findall(".//datasource"):
        ds_name = ds.get("name", "")
        if ds_name == "Parameters":
            continue
        # Pass 1: exact caption match (display name)
        for col in ds.findall(".//column"):
            caption = col.get("caption", "")
            if caption.lower() == clean.lower():
                name = col.get("name", "")
                internal = name.strip("[]")
                role = col.get("role", "dimension")
                col_type = col.get("type", "nominal")
                has_calc = col.find(".//calculation") is not None
                if role == "measure":
                    prefix = "usr" if has_calc else "sum"
                    suffix = "qk"
                else:
                    prefix = "none"
                    suffix = "ok" if col_type == "ordinal" else "nk"
                return f"<[{ds_name}].[{prefix}:{internal}:{suffix}]>"
        # Pass 2: internal name match (fallback)
        for col in ds.findall(".//column"):
            name = col.get("name", "")
            internal = name.strip("[]")
            if internal.lower() == clean.lower():
                role = col.get("role", "dimension")
                col_type = col.get("type", "nominal")
                has_calc = col.find(".//calculation") is not None
                if role == "measure":
                    prefix = "usr" if has_calc else "sum"
                    suffix = "qk"
                else:
                    prefix = "none"
                    suffix = "ok" if col_type == "ordinal" else "nk"
                return f"<[{ds_name}].[{prefix}:{internal}:{suffix}]>"

    # No match found — return as-is
    return simple_name


def _build_tooltip_xml(tooltip_lines: List[dict], root) -> etree._Element:
    """Build a <customized-tooltip> element from structured tooltip_lines.

    Each line in tooltip_lines contains 'segments' — a list of dicts with:
        text: str — The display text or field reference
        bold: bool — Whether text is bold (maps to <run bold="true">)
        fontcolor: str — Hex color like '#787878'
        fontname: str — Font name like 'Tableau Bold'
        fontsize: str — Font size like '9'
    """
    nsmap = {"user": "http://www.tableausoftware.com/xml/user"}
    ct = etree.Element("customized-tooltip", nsmap=nsmap)
    ft = etree.SubElement(ct, "formatted-text")

    for line_idx, line in enumerate(tooltip_lines):
        segments = line.get("segments", [])
        for seg in segments:
            run = etree.SubElement(ft, "run")
            text = seg.get("text", "")

            # Resolve simple field references like <FieldName>
            # Check if text contains field references in < > brackets
            import re as _re
            parts = _re.split(r'(<[^>]+>)', text)
            resolved_parts = []
            for part in parts:
                if part.startswith("<") and part.endswith(">"):
                    resolved_parts.append(_resolve_field_ref(part, root))
                else:
                    resolved_parts.append(part)
            run.text = "".join(resolved_parts)

            # Set formatting attributes
            if seg.get("bold"):
                run.set("bold", "true")
            if seg.get("fontcolor"):
                run.set("fontcolor", seg["fontcolor"])
            if seg.get("fontname"):
                run.set("fontname", seg["fontname"])
            if seg.get("fontsize"):
                run.set("fontsize", str(seg["fontsize"]))

        # Add line break between lines (not after last line)
        if line_idx < len(tooltip_lines) - 1:
            br_run = etree.SubElement(ft, "run")
            br_run.text = "\n"

    return ct


@mcp.tool(
    name="tableau_set_tooltip",
    annotations={
        "title": "Set Worksheet Tooltip",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": False,
        "openWorldHint": False,
    },
)
async def tableau_set_tooltip(params: SetTooltipInput) -> str:
    """Set or replace a customized tooltip on a worksheet.

    Tableau tooltips use <run> elements with formatting attributes (bold, fontcolor,
    fontname, fontsize) — NOT HTML tags like <b> or <i>. This tool generates the
    correct XML structure.

    Field references can be simple ('<FieldName>') which will be auto-resolved
    to fully-qualified form, or already fully-qualified ('<[datasource].[field]>').

    Call tableau_save_workbook afterwards to persist.

    Example tooltip_lines:
    [
        {"segments": [
            {"text": "Region: ", "bold": true, "fontcolor": "#787878", "fontsize": "9"},
            {"text": "<Region>", "fontname": "Tableau Bold", "fontsize": "9"}
        ]},
        {"segments": [
            {"text": "Sales: ", "fontcolor": "#787878", "fontsize": "9"},
            {"text": "<Sales>", "bold": true, "fontsize": "9"}
        ]}
    ]

    Args:
        params: Contains filepath, worksheet_name, and tooltip_lines.

    Returns:
        str: Confirmation message with tooltip details.
    """
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        # Find the worksheet
        ws = None
        for w in root.findall(".//worksheet"):
            if w.get("name", "") == params.worksheet_name:
                ws = w
                break

        if ws is None:
            available = [w.get("name", "?") for w in root.findall(".//worksheet")]
            return (
                f"Worksheet '{params.worksheet_name}' not found.\n\n"
                f"Available worksheets: {', '.join(available)}"
            )

        # Build the new tooltip element
        new_tooltip = _build_tooltip_xml(params.tooltip_lines, root)

        # Find existing customized-tooltip and replace, or insert new one
        existing = ws.find(".//customized-tooltip")
        if existing is not None:
            parent = existing.getparent()
            idx = list(parent).index(existing)
            parent.remove(existing)
            parent.insert(idx, new_tooltip)
            action = "Replaced existing"
        else:
            # Insert into the first <pane> element under <table>
            table = ws.find(".//table")
            if table is not None:
                pane = table.find(".//pane")
                if pane is not None:
                    pane.append(new_tooltip)
                    action = "Added new"
                else:
                    # Add directly to table view
                    view = table.find("view")
                    if view is not None:
                        view.append(new_tooltip)
                        action = "Added new (to view)"
                    else:
                        table.append(new_tooltip)
                        action = "Added new (to table)"
            else:
                return f"Error: Worksheet '{params.worksheet_name}' has no table element."

        # Cache the modified tree
        _workbook_cache[os.path.expanduser(params.filepath)] = tree

        # Count segments for summary
        total_segments = sum(len(line.get("segments", [])) for line in params.tooltip_lines)
        total_lines = len(params.tooltip_lines)

        return (
            f"✅ {action} tooltip on worksheet **{params.worksheet_name}**.\n\n"
            f"**{total_lines} lines** with **{total_segments} text segments** total.\n\n"
            f"**Formatting features used:** "
            f"{'bold, ' if any(s.get('bold') for l in params.tooltip_lines for s in l.get('segments', [])) else ''}"
            f"{'fontcolor, ' if any(s.get('fontcolor') for l in params.tooltip_lines for s in l.get('segments', [])) else ''}"
            f"{'fontname, ' if any(s.get('fontname') for l in params.tooltip_lines for s in l.get('segments', [])) else ''}"
            f"{'fontsize' if any(s.get('fontsize') for l in params.tooltip_lines for s in l.get('segments', [])) else ''}"
            f"\n\n**Important:** Call `tableau_save_workbook` to persist this change."
        )

    except Exception as e:
        return f"Error setting tooltip: {type(e).__name__}: {e}"


# --- Helpers for worksheet creation ---

# Mapping from qualifier prefix to column-instance derivation attribute
_PREFIX_TO_DERIVATION = {
    "none": "None", "sum": "Sum", "usr": "User", "avg": "Avg",
    "cnt": "Count", "ctd": "CountD", "min": "Min", "max": "Max",
    "mn": "Month", "tmn": "Month-Trunc", "yr": "Year", "tyr": "Year-Trunc",
    "qr": "Quarter", "twk": "Week-Trunc",
}


def _resolve_field_full(simple_name: str, ds_elem, ds_name: str):
    """Resolve a field name to qualified ref plus column/column-instance metadata.

    Returns dict with keys: qualified_ref, column_elem, column_instance_elem, or None.
    """
    clean = simple_name.strip("<>[] \t")
    if not clean:
        return None

    explicit_prefix = None
    explicit_suffix = None
    
    # Try parsing explicit formatting like prefix:name:suffix
    # e.g., qr:Order Date:ok
    parts = clean.split(":")
    if len(parts) == 3:
        explicit_prefix = parts[0]
        clean = parts[1]
        explicit_suffix = parts[2]
        
    # Strip " (Custom SQL Query)" for robust matching
    clean = clean.replace(" (Custom SQL Query)", "")

    # Search: caption first, then internal name
    for match_pass in ("caption", "internal"):
        for col in ds_elem.findall(".//column"):
            caption = col.get("caption", "").replace(" (Custom SQL Query)", "")
            name = col.get("name", "")
            internal = name.strip("[]").replace(" (Custom SQL Query)", "")

            if match_pass == "caption" and caption.lower() != clean.lower():
                continue
            if match_pass == "internal" and internal.lower() != clean.lower():
                continue

            role = col.get("role", "dimension")
            col_type = col.get("type", "nominal")
            has_calc = col.find(".//calculation") is not None

            # Determine qualifier
            prefix = explicit_prefix
            suffix = explicit_suffix
            
            if not prefix or not suffix:
                if role == "measure":
                    prefix = prefix or ("usr" if has_calc else "sum")
                    suffix = suffix or "qk"
                else:
                    prefix = prefix or "none"
                    suffix = suffix or ("ok" if col_type == "ordinal" else "nk")

            qualified_name = f"[{prefix}:{name.strip('[]')}:{suffix}]"
            full_ref = f"[{ds_name}].{qualified_name}"
            derivation = _PREFIX_TO_DERIVATION.get(prefix, "None")
            ci_type = "quantitative" if suffix == "qk" else ("ordinal" if suffix == "ok" else "nominal")

            return {
                "qualified_ref": full_ref,
                "qualified_name": qualified_name,
                "column_elem": col,
                "internal_name": internal,
                "prefix": prefix,
                "suffix": suffix,
                "derivation": derivation,
                "ci_type": ci_type,
            }

    return None


# --- Tool: Add Totals ---

_TABLE_ELEMENT_ORDER = [
    "view", "panes", "rows", "cols", "subtotals", "format"
]

def _insert_in_table_order(table: etree._Element, tag: str) -> etree._Element:
    try:
        tag_idx = _TABLE_ELEMENT_ORDER.index(tag)
    except ValueError:
        return etree.SubElement(table, tag)

    insert_pos = 0
    for i, child in enumerate(table):
        try:
            child_idx = _TABLE_ELEMENT_ORDER.index(child.tag)
            if child_idx <= tag_idx:
                insert_pos = i + 1
        except ValueError:
            pass
            
    elem = etree.Element(tag)
    table.insert(insert_pos, elem)
    return elem


@mcp.tool(
    name="tableau_add_totals",
    annotations={
        "title": "Add Grand Totals",
        "readOnlyHint": False,
    },
)
async def tableau_add_totals(params: AddTotalsInput) -> str:
    """Safely inject Grand Totals into a worksheet's layout schema.
    
    This command parses the DTD order required by Tableau for the 
    <table> block and injects <subtotals> and <grand-total> elements
    to ensure the XML does not become corrupt.
    """
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        
        ws = root.find(f".//worksheet[@name='{params.worksheet_name}']")
        if ws is None:
            return f"Error: Worksheet '{params.worksheet_name}' not found."
            
        table = ws.find("table")
        if table is None:
            return f"Error: Worksheet '{params.worksheet_name}' has no <table> object."

        # Add <subtotals> block if one doesn't exist
        subtotals = table.find("subtotals")
        if subtotals is None:
            subtotals = _insert_in_table_order(table, "subtotals")
            
        # Clean current grand totals first to avoid duplicates
        for gt in subtotals.findall("grand-total"):
            subtotals.remove(gt)
            
        if params.row_totals:
            etree.SubElement(subtotals, "grand-total", row="true")
        if params.col_totals:
            etree.SubElement(subtotals, "grand-total", col="true")

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"Successfully added Grand Totals to '{params.worksheet_name}'.\n\n"
            f"- **Rows:** {params.row_totals}\n"
            f"- **Cols:** {params.col_totals}\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )

    except Exception as e:
        return f"Error adding grand totals: {type(e).__name__}: {e}"


# --- Tool: Create Worksheet ---

@mcp.tool(
    name="tableau_create_worksheet",
    annotations={
        "title": "Create a New Worksheet",
        "readOnlyHint": False,
    },
)
async def tableau_create_worksheet(params: CreateWorksheetInput) -> str:
    """Create a new worksheet in a Tableau workbook.

    Builds a complete worksheet XML element with the specified fields on
    Rows/Columns shelves, mark type, and optional encodings. Also creates
    the matching <window> entry. Field names are auto-resolved to qualified
    Tableau references.

    Call tableau_save_workbook afterwards to persist.
    """
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        # Check worksheet name doesn't already exist
        existing_names = [w.get("name", "") for w in root.findall(".//worksheet")]
        if params.worksheet_name in existing_names:
            return f"Error: Worksheet '{params.worksheet_name}' already exists."

        # Select datasource
        datasources = [
            ds for ds in root.findall("./datasources/datasource")
            if ds.get("name", "") != "Parameters"
        ]
        if not datasources:
            return "Error: No datasources found in workbook."

        ds_elem = None
        if params.datasource_name:
            for ds in datasources:
                if ds.get("name") == params.datasource_name or ds.get("caption") == params.datasource_name:
                    ds_elem = ds
                    break
            if ds_elem is None:
                names = [f"{ds.get('caption', '')} ({ds.get('name', '')})" for ds in datasources]
                return f"Datasource not found. Available: {', '.join(names)}"
        elif len(datasources) == 1:
            ds_elem = datasources[0]
        else:
            names = [f"{ds.get('caption', '')} ({ds.get('name', '')})" for ds in datasources]
            return f"Multiple datasources. Please specify datasource_name. Available: {', '.join(names)}"

        ds_name = ds_elem.get("name", "")
        ds_caption = ds_elem.get("caption", ds_name)

        # Collect all fields that need resolution
        all_field_names = list(params.rows) + list(params.cols) + list(params.detail)
        if params.color:
            all_field_names.append(params.color)
        if params.size:
            all_field_names.append(params.size)
        if params.label:
            all_field_names.append(params.label)

        # Resolve all fields
        resolved = {}  # field_name -> resolution dict
        errors = []
        for fname in all_field_names:
            if fname in resolved:
                continue
            info = _resolve_field_full(fname, ds_elem, ds_name)
            if info is None:
                errors.append(fname)
            else:
                resolved[fname] = info

        if errors:
            return f"Error: Could not resolve fields: {', '.join(errors)}"

        # Build the worksheet XML
        nsmap = {"user": "http://www.tableausoftware.com/xml/user"}
        ws = etree.Element("worksheet", nsmap=nsmap)
        ws.set("name", params.worksheet_name)

        # Optional title
        if params.title:
            lo = etree.SubElement(ws, "layout-options")
            title_el = etree.SubElement(lo, "title")
            ft = etree.SubElement(title_el, "formatted-text")
            run = etree.SubElement(ft, "run")
            run.text = params.title

        # <table>
        table = etree.SubElement(ws, "table")

        # <view>
        view = etree.SubElement(table, "view")

        # <datasources>
        dss = etree.SubElement(view, "datasources")
        ds_ref = etree.SubElement(dss, "datasource")
        ds_ref.set("caption", ds_caption)
        ds_ref.set("name", ds_name)

        # <datasource-dependencies>
        deps = etree.SubElement(view, "datasource-dependencies")
        deps.set("datasource", ds_name)
        
        # Determine if we need to auto-configure Measure Names/Values
        measure_filter_refs = []
        if params.measure_filter:
            # We must resolve all these fields to measure their refs
            for mf in params.measure_filter:
                if mf not in resolved:
                    res = _resolve_field_full(mf, ds_elem, ds_name)
                    if res:
                        resolved[mf] = res
                
                if mf in resolved:
                    measure_filter_refs.append(resolved[mf]["qualified_ref"])
                    
            if measure_filter_refs:
                # Force Mark Type to Square for a grid
                params.mark_type = "square"
                # Add Measure Names to cols if not already in cols or rows
                if "[:Measure Names]" not in params.cols and "[:Measure Names]" not in params.rows:
                    params.cols.append("[:Measure Names]")
                # Add explicit dependency if missing
                if "[:Measure Names]" not in resolved:
                    resolved["[:Measure Names]"] = {
                        "qualified_ref": f"[{ds_name}].[:Measure Names]",
                        "internal_name": "[:Measure Names]",
                        "qualified_name": "[:Measure Names]",
                        "derivation": "None",
                        "ci_type": "nominal",
                        "column_elem": etree.Element("column", {"name": "[:Measure Names]", "role": "dimension", "type": "nominal"})
                    }
                if "[Multiple Values]" not in resolved:
                    resolved["[Multiple Values]"] = {
                        "qualified_ref": f"[{ds_name}].[Multiple Values]",
                        "internal_name": "[Multiple Values]",
                        "qualified_name": "[Multiple Values]",
                        "derivation": "None",
                        "ci_type": "quantitative",
                        "column_elem": etree.Element("column", {"name": "[Multiple Values]", "role": "measure", "type": "quantitative"})
                    }
                # Force Text encoding to [Multiple Values]
                params.label = "[Multiple Values]"

        # Add column definitions and column-instances for all resolved fields
        added_columns = set()
        added_instances = set()
        for fname, info in resolved.items():
            internal = info["internal_name"]
            if internal not in added_columns:
                # Deep copy the column element from the datasource
                col_copy = copy.deepcopy(info["column_elem"])
                deps.append(col_copy)
                added_columns.add(internal)

            qname = info["qualified_name"]
            if qname not in added_instances:
                ci = etree.SubElement(deps, "column-instance")
                ci.set("column", f"[{internal}]")
                ci.set("derivation", info["derivation"])
                ci.set("name", qname)
                ci.set("pivot", "key")
                ci.set("type", info["ci_type"])
                added_instances.add(qname)

        # <aggregation>
        agg = etree.SubElement(view, "aggregation")
        agg.set("value", "true")

        # <style> (empty but required)
        etree.SubElement(table, "style")

        # <panes>
        panes = etree.SubElement(table, "panes")
        pane = etree.SubElement(panes, "pane")
        pane.set("selection-relaxation-option", "selection-relaxation-disallow")
        pane_view = etree.SubElement(pane, "view")
        bd = etree.SubElement(pane_view, "breakdown")
        bd.set("value", "auto")

        # <mark>
        mark = etree.SubElement(pane, "mark")
        mark.set("class", params.mark_type)

        # <encodings>
        encodings = etree.SubElement(pane, "encodings")
        if params.color and params.color in resolved:
            enc = etree.SubElement(encodings, "color")
            enc.set("column", resolved[params.color]["qualified_ref"])
        if params.size and params.size in resolved:
            enc = etree.SubElement(encodings, "size")
            enc.set("column", resolved[params.size]["qualified_ref"])
        if params.label and params.label in resolved:
            enc = etree.SubElement(encodings, "text")
            enc.set("column", resolved[params.label]["qualified_ref"])
        for d in params.detail:
            if d in resolved:
                enc = etree.SubElement(encodings, "lod")
                enc.set("column", resolved[d]["qualified_ref"])

        # <rows> and <cols>
        def _build_shelf(field_names):
            if not field_names:
                return ""
            refs = [resolved[f]["qualified_ref"] for f in field_names if f in resolved]
            if len(refs) == 1:
                return refs[0]
            # Nesting with /
            return "(" + " / ".join(refs) + ")"

        rows_el = etree.SubElement(table, "rows")
        rows_el.text = _build_shelf(params.rows) if params.rows else None
        cols_el = etree.SubElement(table, "cols")
        cols_el.text = _build_shelf(params.cols) if params.cols else None
        
        # Add the explicit Filter block for Measure Names if requested
        if measure_filter_refs:
            # We need to use the specialized namespace for Tableau operations
            NS_USER = "http://www.tableausoftware.com/xml/user"
            filter_elem = etree.SubElement(table, "filter")
            filter_elem.set("class", "categorical")
            filter_elem.set("column", resolved["[:Measure Names]"]["qualified_ref"])
            
            gf = etree.SubElement(filter_elem, "groupfilter")
            gf.set("function", "union")
            gf.set(etree.QName(NS_USER, "op"), "manual")
            for ref in measure_filter_refs:
                sub_gf = etree.SubElement(gf, "groupfilter")
                sub_gf.set("function", "member")
                sub_gf.set("level", resolved["[:Measure Names]"]["qualified_ref"])
                # Extract the pure string name explicitly, e.g. [sum:Bonus:qk] -> turn it into a string literal
                # e.g &quot;[federated.0p2e2a012q2x2g139ok1g04y6e80].[sum:Bonus:qk]&quot;
                sub_gf.set("member", f"&quot;{ref}&quot;")

        # <simple-id>
        sid = etree.SubElement(ws, "simple-id")
        sid.set("uuid", "{" + str(uuid.uuid4()).upper() + "}")

        # Insert worksheet into <worksheets> section
        worksheets_parent = root.find(".//worksheets")
        if worksheets_parent is None:
            worksheets_parent = etree.SubElement(root, "worksheets")
        worksheets_parent.append(ws)

        # Build and insert <window> entry
        win = etree.Element("window", nsmap=nsmap)
        win.set("class", "worksheet")
        if params.hidden:
            win.set("hidden", "true")
        win.set("name", params.worksheet_name)

        cards = etree.SubElement(win, "cards")
        # Left edge
        left = etree.SubElement(cards, "edge")
        left.set("name", "left")
        left_strip = etree.SubElement(left, "strip")
        left_strip.set("size", "234")
        for card_type in ["pages", "filters", "marks"]:
            c = etree.SubElement(left_strip, "card")
            c.set("type", card_type)
        # Top edge
        top = etree.SubElement(cards, "edge")
        top.set("name", "top")
        for card_type in ["columns", "rows"]:
            s = etree.SubElement(top, "strip")
            s.set("size", "2147483647")
            c = etree.SubElement(s, "card")
            c.set("type", card_type)
        title_strip = etree.SubElement(top, "strip")
        title_strip.set("size", "0")
        tc = etree.SubElement(title_strip, "card")
        tc.set("type", "title")

        win_sid = etree.SubElement(win, "simple-id")
        win_sid.set("uuid", "{" + str(uuid.uuid4()).upper() + "}")

        # Insert window into <windows> section
        windows_parent = root.find(".//windows")
        if windows_parent is None:
            windows_parent = etree.SubElement(root, "windows")
        windows_parent.append(win)

        # Cache modified tree
        _workbook_cache[os.path.expanduser(params.filepath)] = tree

        # Build summary
        shelf_info = []
        if params.rows:
            shelf_info.append(f"Rows: {', '.join(params.rows)}")
        if params.cols:
            shelf_info.append(f"Cols: {', '.join(params.cols)}")
        enc_info = []
        if params.color:
            enc_info.append(f"Color={params.color}")
        if params.size:
            enc_info.append(f"Size={params.size}")
        if params.label:
            enc_info.append(f"Label={params.label}")
        if params.detail:
            enc_info.append(f"Detail={', '.join(params.detail)}")

        return (
            f"✅ Created worksheet **{params.worksheet_name}**\n\n"
            f"**Datasource:** {ds_caption}\n"
            f"**Mark type:** {params.mark_type}\n"
            f"**Shelves:** {'; '.join(shelf_info) if shelf_info else 'empty'}\n"
            f"**Encodings:** {'; '.join(enc_info) if enc_info else 'none'}\n"
            f"**Fields resolved:** {len(resolved)}\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist this change."
        )

    except Exception as e:
        return f"Error creating worksheet: {type(e).__name__}: {e}"


# --- Tool #35: Add Worksheet Filter ---


class AddWorksheetFilterInput(BaseModel):
    """Input for adding a filter to a worksheet."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    filepath: str = Field(..., min_length=1, description="Absolute path to a .twb or .twbx file")
    worksheet_name: str = Field(..., min_length=1, description="Name of the worksheet to add the filter to")
    field_name: str = Field(..., min_length=1, description="Field to filter on (e.g., 'Region', 'Order Date', 'Sales')")
    filter_type: str = Field(
        default="categorical",
        description="'categorical' for dimension filters, 'quantitative' for numeric/date range filters"
    )
    mode: str = Field(
        default="include",
        description=(
            "For categorical: 'include' (keep only listed values), "
            "'exclude' (remove listed values), 'all' (show all - quick filter). "
            "For quantitative: 'range' (min+max), 'min' (min only), 'max' (max only)"
        ),
    )
    values: Optional[List[str]] = Field(
        default=None,
        description="Values to include/exclude for categorical filters (e.g., ['East', 'West'])"
    )
    min_value: Optional[str] = Field(
        default=None,
        description="Minimum value for quantitative filters (e.g., '1000', '#2022-01-01#' for dates)"
    )
    max_value: Optional[str] = Field(
        default=None,
        description="Maximum value for quantitative filters (e.g., '50000', '#2025-12-31#' for dates)"
    )
    datasource_name: Optional[str] = Field(
        default=None,
        description="Datasource name. If omitted and only one datasource exists, it is used automatically."
    )


@mcp.tool(
    name="tableau_add_worksheet_filter",
    annotations={
        "title": "Add a Filter to a Worksheet",
        "readOnlyHint": False,
    },
)
async def tableau_add_worksheet_filter(params: AddWorksheetFilterInput) -> str:
    """Add a categorical or quantitative filter to a worksheet.

    Supports:
    - Categorical include: keep only specified values
    - Categorical exclude: remove specified values
    - Categorical all: show all values (useful for quick filter display)
    - Quantitative range: filter by min/max numeric or date range
    - Quantitative min/max: filter by single bound

    Call tableau_save_workbook afterwards to persist.
    """
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        nsmap = {"user": "http://www.tableausoftware.com/xml/user"}

        # Find the worksheet
        ws = None
        for w in root.findall(".//worksheet"):
            if w.get("name") == params.worksheet_name:
                ws = w
                break
        if ws is None:
            available = [w.get("name", "") for w in root.findall(".//worksheet")]
            return f"Error: Worksheet '{params.worksheet_name}' not found. Available: {', '.join(available)}"

        # Find the <view> element inside <table>
        table = ws.find(".//table")
        if table is None:
            return f"Error: Worksheet '{params.worksheet_name}' has no <table> element."
        view = table.find("view")
        if view is None:
            view = etree.SubElement(table, "view")

        # Resolve datasource
        datasources = [
            ds for ds in root.findall("./datasources/datasource")
            if ds.get("name", "") != "Parameters"
        ]
        if not datasources:
            return "Error: No datasources found in workbook."

        ds_elem = None
        if params.datasource_name:
            for ds in datasources:
                if ds.get("name") == params.datasource_name or ds.get("caption") == params.datasource_name:
                    ds_elem = ds
                    break
            if ds_elem is None:
                names = [f"{ds.get('caption', '')} ({ds.get('name', '')})" for ds in datasources]
                return f"Datasource not found. Available: {', '.join(names)}"
        elif len(datasources) == 1:
            ds_elem = datasources[0]
        else:
            names = [f"{ds.get('caption', '')} ({ds.get('name', '')})" for ds in datasources]
            return f"Multiple datasources. Please specify datasource_name. Available: {', '.join(names)}"

        ds_name = ds_elem.get("name", "")

        # Resolve the field
        info = _resolve_field_full(params.field_name, ds_elem, ds_name)
        if info is None:
            return f"Error: Could not resolve field '{params.field_name}' in datasource."

        qualified_ref = info["qualified_ref"]
        qualified_name = info["qualified_name"]

        # Check if filter already exists for this field — remove it first
        for existing in view.findall("filter"):
            if existing.get("column") == qualified_ref:
                view.remove(existing)

        # Build the filter element
        filter_type = params.filter_type.lower()
        mode = params.mode.lower()

        if filter_type == "categorical":
            filt = etree.SubElement(view, "filter", nsmap=nsmap)
            filt.set("class", "categorical")
            filt.set("column", qualified_ref)

            if mode == "all":
                # Show all values — quick filter
                gf = etree.SubElement(filt, "groupfilter")
                gf.set("function", "level-members")
                gf.set("level", qualified_name)
                gf.set("{http://www.tableausoftware.com/xml/user}ui-enumeration", "all")
                gf.set("{http://www.tableausoftware.com/xml/user}ui-marker", "enumerate")
                desc = f"all values (quick filter)"

            elif mode == "include":
                if not params.values:
                    return "Error: 'values' required for categorical include filter."

                if len(params.values) == 1:
                    # Single value — use member function
                    gf = etree.SubElement(filt, "groupfilter")
                    gf.set("function", "member")
                    gf.set("level", qualified_name)
                    gf.set("member", params.values[0])
                    gf.set("{http://www.tableausoftware.com/xml/user}ui-domain", "relevant")
                    gf.set("{http://www.tableausoftware.com/xml/user}ui-enumeration", "inclusive")
                    gf.set("{http://www.tableausoftware.com/xml/user}ui-marker", "enumerate")
                else:
                    # Multiple values — use union
                    gf = etree.SubElement(filt, "groupfilter")
                    gf.set("function", "union")
                    gf.set("{http://www.tableausoftware.com/xml/user}ui-domain", "database")
                    gf.set("{http://www.tableausoftware.com/xml/user}ui-enumeration", "inclusive")
                    gf.set("{http://www.tableausoftware.com/xml/user}ui-marker", "enumerate")
                    for val in params.values:
                        member = etree.SubElement(gf, "groupfilter")
                        member.set("function", "member")
                        member.set("level", qualified_name)
                        member.set("member", val)
                desc = f"include {len(params.values)} values: {', '.join(params.values[:5])}"
                if len(params.values) > 5:
                    desc += f"... (+{len(params.values) - 5} more)"

            elif mode == "exclude":
                if not params.values:
                    return "Error: 'values' required for categorical exclude filter."

                gf = etree.SubElement(filt, "groupfilter")
                gf.set("function", "except")
                gf.set("{http://www.tableausoftware.com/xml/user}ui-domain", "database")
                gf.set("{http://www.tableausoftware.com/xml/user}ui-enumeration", "inclusive")
                gf.set("{http://www.tableausoftware.com/xml/user}ui-marker", "enumerate")

                # All members
                all_members = etree.SubElement(gf, "groupfilter")
                all_members.set("function", "level-members")
                all_members.set("level", qualified_name)

                # Members to exclude
                if len(params.values) == 1:
                    exc = etree.SubElement(gf, "groupfilter")
                    exc.set("function", "member")
                    exc.set("level", qualified_name)
                    exc.set("member", params.values[0])
                else:
                    exc_union = etree.SubElement(gf, "groupfilter")
                    exc_union.set("function", "union")
                    for val in params.values:
                        member = etree.SubElement(exc_union, "groupfilter")
                        member.set("function", "member")
                        member.set("level", qualified_name)
                        member.set("member", val)

                desc = f"exclude {len(params.values)} values: {', '.join(params.values[:5])}"
                if len(params.values) > 5:
                    desc += f"... (+{len(params.values) - 5} more)"
            else:
                return f"Error: Unknown mode '{mode}' for categorical filter. Use 'include', 'exclude', or 'all'."

        elif filter_type == "quantitative":
            filt = etree.SubElement(view, "filter", nsmap=nsmap)
            filt.set("class", "quantitative")
            filt.set("column", qualified_ref)
            filt.set("included-values", "in-range")

            if mode == "range":
                if not params.min_value or not params.max_value:
                    return "Error: Both 'min_value' and 'max_value' required for quantitative range filter."
                mn = etree.SubElement(filt, "min")
                mn.text = params.min_value
                mx = etree.SubElement(filt, "max")
                mx.text = params.max_value
                desc = f"range {params.min_value} to {params.max_value}"

            elif mode == "min":
                if not params.min_value:
                    return "Error: 'min_value' required for quantitative min filter."
                filt.set("included-values", "in-range")
                mn = etree.SubElement(filt, "min")
                mn.text = params.min_value
                desc = f"min {params.min_value}"

            elif mode == "max":
                if not params.max_value:
                    return "Error: 'max_value' required for quantitative max filter."
                filt.set("included-values", "in-range")
                mx = etree.SubElement(filt, "max")
                mx.text = params.max_value
                desc = f"max {params.max_value}"

            else:
                return f"Error: Unknown mode '{mode}' for quantitative filter. Use 'range', 'min', or 'max'."

        else:
            return f"Error: Unknown filter_type '{filter_type}'. Use 'categorical' or 'quantitative'."

        # Cache modified tree
        _workbook_cache[os.path.expanduser(params.filepath)] = tree

        return (
            f"✅ Added **{filter_type}** filter to worksheet **{params.worksheet_name}**\n\n"
            f"**Field:** {params.field_name}\n"
            f"**Column:** `{qualified_ref}`\n"
            f"**Filter:** {desc}\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist this change."
        )

    except Exception as e:
        return f"Error adding filter: {type(e).__name__}: {e}"


# =============================================================================
# Tool #36: Remove Worksheet
# =============================================================================

class RemoveWorksheetInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name of the worksheet to remove", min_length=1)

@mcp.tool(
    name="tableau_remove_worksheet",
    description="Remove a worksheet and clean up all references (dashboard zones, actions, windows)."
)
async def tableau_remove_worksheet(params: RemoveWorksheetInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        nsmap = {"user": "http://www.tableausoftware.com/xml/user"}
        
        # Find the worksheet
        ws_elem = None
        for ws in root.findall(".//worksheet"):
            if ws.get("name") == params.worksheet_name:
                ws_elem = ws
                break
        
        if ws_elem is None:
            avail = [ws.get("name") for ws in root.findall(".//worksheet")]
            return f"Error: Worksheet '{params.worksheet_name}' not found.\nAvailable: {', '.join(avail)}"
        
        removed_refs = []
        
        # 1. Remove the worksheet element itself
        ws_parent = ws_elem.getparent()
        if ws_parent is not None:
            ws_parent.remove(ws_elem)
            removed_refs.append("worksheet element")
        
        # 2. Remove window entry
        for win in root.findall(".//window"):
            if win.get("name") == params.worksheet_name:
                win.getparent().remove(win)
                removed_refs.append("window entry")
                break
        
        # 3. Remove dashboard zones referencing this worksheet
        zone_count = 0
        for zone in root.findall(".//zone"):
            if zone.get("name") == params.worksheet_name:
                parent = zone.getparent()
                if parent is not None:
                    parent.remove(zone)
                    zone_count += 1
        if zone_count:
            removed_refs.append(f"{zone_count} dashboard zone(s)")
        
        # 4. Remove viewpoints referencing this worksheet
        vp_count = 0
        for vp in root.findall(".//viewpoint"):
            if vp.get("name") == params.worksheet_name:
                vp.getparent().remove(vp)
                vp_count += 1
        if vp_count:
            removed_refs.append(f"{vp_count} viewpoint(s)")
        
        # 5. Clean up actions referencing this worksheet
        action_count = 0
        for action in root.findall(".//action"):
            sources = action.findall(".//source")
            targets = action.findall(".//target")
            
            remove_action = False
            for s in sources:
                if s.get("worksheet") == params.worksheet_name:
                    remove_action = True
                    break
            for t in targets:
                if t.get("worksheet") == params.worksheet_name:
                    remove_action = True
                    break
            
            if remove_action:
                action.getparent().remove(action)
                action_count += 1
        if action_count:
            removed_refs.append(f"{action_count} action(s)")
        
        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        
        return (
            f"✅ Removed worksheet **{params.worksheet_name}**\n\n"
            f"**Cleaned up:** {', '.join(removed_refs)}\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist this change."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #37: Add Sort to Worksheet
# =============================================================================

class AddSortInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name of the worksheet")
    field_name: str = Field(..., description="Field to sort on (e.g., 'Sales', 'Category')")
    direction: str = Field(default="DESC", description="Sort direction: 'ASC' or 'DESC'")
    sort_type: str = Field(default="natural", description="Sort type: 'natural' (alphabetic/numeric), 'field' (sort by another measure), 'manual' (custom order)")
    sort_by_field: Optional[str] = Field(default=None, description="For 'field' sort: the measure to sort by (e.g., 'Sales')")
    sort_aggregation: str = Field(default="sum", description="Aggregation for sort-by-field: 'sum', 'avg', 'min', 'max', 'count'")
    manual_order: Optional[List[str]] = Field(default=None, description="For 'manual' sort: ordered list of values")
    datasource_name: Optional[str] = Field(default=None, description="Datasource name (auto-detects from worksheet if omitted)")


def _find_ws_datasource(root, ws, datasource_name=None):
    """Find the primary datasource used by a worksheet.
    
    Strategy:
    1. If datasource_name provided, find it directly
    2. Look at worksheet's datasource-dependencies (skip Parameters)
    3. Look at rows/cols field references for datasource name
    4. Fall back to first non-Parameters datasource in workbook
    
    Returns (datasource_element, ds_internal_name) or raises ValueError.
    """
    # All top-level datasources (with columns defined)
    top_ds = {}
    for ds in root.findall("./datasources/datasource"):
        name = ds.get("name", "")
        if name != "Parameters":
            top_ds[name] = ds
    
    if not top_ds:
        raise ValueError("No datasources found in this workbook.")
    
    # If specific datasource requested
    if datasource_name:
        for name, ds in top_ds.items():
            cap = ds.get("caption", "")
            if datasource_name in (cap, name):
                return ds, name
        avail = [f"{ds.get('caption', '')} ({n})" for n, ds in top_ds.items()]
        raise ValueError(f"Datasource '{datasource_name}' not found. Available: {', '.join(avail)}")
    
    # Auto-detect from worksheet datasource-dependencies
    ws_ds_names = set()
    for dep in ws.findall(".//datasource-dependencies"):
        dep_ds = dep.get("datasource", "")
        if dep_ds and dep_ds != "Parameters" and dep_ds in top_ds:
            ws_ds_names.add(dep_ds)
    
    # Also check rows/cols text for datasource references
    table = ws.find(".//table")
    if table is not None:
        for elem_name in ("rows", "cols"):
            elem = table.find(elem_name)
            if elem is not None and elem.text:
                for ds_name in top_ds:
                    if ds_name in elem.text:
                        ws_ds_names.add(ds_name)
    
    if len(ws_ds_names) == 1:
        name = ws_ds_names.pop()
        return top_ds[name], name
    elif len(ws_ds_names) > 1:
        # Return the first one that has the most columns (primary datasource)
        best = max(ws_ds_names, key=lambda n: len(top_ds[n].findall("column")))
        return top_ds[best], best
    
    # Fallback: if only one datasource in workbook
    if len(top_ds) == 1:
        name = list(top_ds.keys())[0]
        return top_ds[name], name
    
    # Multiple datasources, can't determine — pick the one with most columns
    best_name = max(top_ds.keys(), key=lambda n: len(top_ds[n].findall("column")))
    return top_ds[best_name], best_name


def _find_column_in_ds(ds, field_name):
    """Find a column element in a datasource by caption or name.
    Returns column element or None."""
    for col in ds.findall("column"):
        cap = col.get("caption", "")
        name = col.get("name", "").strip("[]")
        role = col.get("role", "")
        if role and (cap == field_name or name == field_name):
            return col
    # Also search nested (less common)
    for col in ds.findall(".//column"):
        cap = col.get("caption", "")
        name = col.get("name", "").strip("[]")
        role = col.get("role", "")
        if role and (cap == field_name or name == field_name):
            return col
    return None


@mcp.tool(
    name="tableau_add_sort",
    description="Add sorting to a worksheet field. Supports natural (alphabetic), field-based (by measure), and manual ordering."
)
async def tableau_add_sort(params: AddSortInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        nsmap = {"user": "http://www.tableausoftware.com/xml/user"}
        
        # Find worksheet
        ws = None
        for w in root.findall(".//worksheet"):
            if w.get("name") == params.worksheet_name:
                ws = w
                break
        if ws is None:
            return f"Error: Worksheet '{params.worksheet_name}' not found."
        
        # Find datasource
        ds, ds_name = _find_ws_datasource(root, ws, params.datasource_name)
        
        # Resolve field to qualified name
        field_col = _find_column_in_ds(ds, params.field_name)
        
        if field_col is None:
            avail = [col.get("caption", "") or col.get("name", "").strip("[]") 
                     for col in ds.findall("column") if col.get("role")]
            return f"Error: Field '{params.field_name}' not found in datasource '{ds.get('caption', ds_name)}'.\nAvailable: {', '.join(avail[:20])}"
        
        col_name = field_col.get("name", "").strip("[]")
        role = field_col.get("role", "dimension")
        
        # Build qualified column reference for the field being sorted
        if role == "dimension":
            qualified = f"[{ds_name}].[none:{col_name}:nk]"
        else:
            qualified = f"[{ds_name}].[sum:{col_name}:qk]"
        
        # Find the table/view inside worksheet
        table = ws.find(".//table")
        if table is None:
            return f"Error: Worksheet '{params.worksheet_name}' has no table element."
        
        view = table.find("view")
        if view is None:
            return f"Error: Worksheet has no view element."
        
        # Remove existing sort on this field
        for existing_sort in view.findall("manual-sort"):
            if existing_sort.get("column") == qualified:
                view.remove(existing_sort)
        for existing_sort in view.findall("sort"):
            if existing_sort.get("column") == qualified:
                view.remove(existing_sort)
        
        direction = params.direction.upper()
        if direction not in ("ASC", "DESC"):
            return "Error: direction must be 'ASC' or 'DESC'"
        
        if params.sort_type == "natural":
            sort_elem = etree.SubElement(view, "sort")
            sort_elem.set("class", "natural")
            sort_elem.set("column", qualified)
            sort_elem.set("direction", direction)
            desc = f"natural {direction}"
            
        elif params.sort_type == "field":
            if not params.sort_by_field:
                return "Error: 'sort_by_field' required for field-based sort."
            
            # Resolve sort-by field
            sort_col = _find_column_in_ds(ds, params.sort_by_field)
            
            if sort_col is None:
                return f"Error: Sort-by field '{params.sort_by_field}' not found in datasource."
            
            sort_col_name = sort_col.get("name", "").strip("[]")
            sort_qualified = f"[{ds_name}].[{sort_col_name}]"
            
            sort_elem = etree.SubElement(view, "sort")
            sort_elem.set("class", "computed")
            sort_elem.set("column", qualified)
            sort_elem.set("direction", direction)
            sort_elem.set("using", sort_qualified)
            sort_elem.set("{http://www.tableausoftware.com/xml/user}sort-by-field-aggregation", params.sort_aggregation)
            desc = f"by {params.sort_by_field} ({params.sort_aggregation}) {direction}"
            
        elif params.sort_type == "manual":
            if not params.manual_order:
                return "Error: 'manual_order' required for manual sort."
            
            sort_elem = etree.SubElement(view, "manual-sort")
            sort_elem.set("column", qualified)
            sort_elem.set("direction", direction)
            for val in params.manual_order:
                member = etree.SubElement(sort_elem, "dictionary")
                member.set("member", val)
            desc = f"manual order ({len(params.manual_order)} values) {direction}"
        else:
            return f"Error: Unknown sort_type '{params.sort_type}'. Use 'natural', 'field', or 'manual'."
        
        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        
        return (
            f"✅ Added sort to worksheet **{params.worksheet_name}**\n\n"
            f"**Field:** {params.field_name}\n"
            f"**Sort:** {desc}\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist this change."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #38: Set Color Palette
# =============================================================================

class SetColorPaletteInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name of the worksheet")
    palette_name: Optional[str] = Field(default=None, description="Built-in palette name (e.g., 'tableau10_0', 'blue_10_0', 'orange_10_0', 'green_10_0', 'seattle-grays-5_0', 'superfishel-stone-10_0')")
    palette_type: str = Field(default="ordered-sequential", description="Palette type: 'ordered-sequential', 'ordered-diverging'")
    custom_colors: Optional[List[str]] = Field(default=None, description="List of hex colors (e.g., ['#1f77b4', '#ff7f0e']). First color also sets default mark color.")
    mark_color: Optional[str] = Field(default=None, description="Set the default mark color (hex, e.g., '#4e79a7'). Works even without a color encoding field.")
    reverse: bool = Field(default=False, description="Reverse the color palette")

@mcp.tool(
    name="tableau_set_color_palette",
    description=(
        "Set colors on a worksheet. Can set the default mark color, "
        "a built-in palette, or custom hex colors on the color encoding."
    )
)
async def tableau_set_color_palette(params: SetColorPaletteInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        
        # Find worksheet
        ws = None
        for w in root.findall(".//worksheet"):
            if w.get("name") == params.worksheet_name:
                ws = w
                break
        if ws is None:
            return f"Error: Worksheet '{params.worksheet_name}' not found."
        
        table = ws.find(".//table")
        if table is None:
            return "Error: No table element in worksheet."
        
        changes = []
        
        # 1. Set mark color in style-rule (works for any worksheet)
        color_to_set = params.mark_color
        if not color_to_set and params.custom_colors and len(params.custom_colors) > 0:
            color_to_set = params.custom_colors[0]
        
        if color_to_set:
            # Find or create style > style-rule[element='mark']
            style = ws.find("style")
            if style is None:
                style = etree.SubElement(ws, "style")
            
            mark_rule = None
            for rule in style.findall("style-rule"):
                if rule.get("element") == "mark":
                    mark_rule = rule
                    break
            
            if mark_rule is None:
                mark_rule = etree.SubElement(style, "style-rule")
                mark_rule.set("element", "mark")
            
            # Find or create the mark-color format
            color_fmt = None
            for fmt in mark_rule.findall("format"):
                if fmt.get("attr") == "mark-color":
                    color_fmt = fmt
                    break
            
            if color_fmt is None:
                color_fmt = etree.SubElement(mark_rule, "format")
                color_fmt.set("attr", "mark-color")
            
            color_fmt.set("value", color_to_set)
            changes.append(f"Mark color → {color_to_set}")
        
        # 2. Set palette on color encoding (if a field is on Color shelf)
        if params.palette_name or (params.custom_colors and len(params.custom_colors) > 1):
            encoding_found = False
            for pane in table.findall(".//pane"):
                encodings = pane.find("encodings")
                if encodings is None:
                    continue
                
                for enc in encodings.findall("encoding"):
                    if enc.get("attr") == "color":
                        encoding_found = True
                        
                        if params.palette_name:
                            enc.set("palette", params.palette_name)
                            changes.append(f"Palette → {params.palette_name}")
                        
                        if params.reverse:
                            enc.set("reverse", "true")
                            changes.append("Reversed")
                        elif "reverse" in enc.attrib:
                            del enc.attrib["reverse"]
                        
                        if params.palette_type:
                            enc.set("type", params.palette_type)
                        
                        if params.custom_colors:
                            # Remove existing map entries
                            for mp in enc.findall("map"):
                                enc.remove(mp)
                            for i, color in enumerate(params.custom_colors):
                                mp = etree.SubElement(enc, "map")
                                mp.set("to", color)
                            changes.append(f"Custom colors ({len(params.custom_colors)})")
                        break
                if encoding_found:
                    break
            
            if not encoding_found:
                if params.palette_name:
                    changes.append(f"⚠️ No color encoding field found — palette '{params.palette_name}' not applied. Add a field to Color first.")
                if params.custom_colors and len(params.custom_colors) > 1:
                    changes.append("⚠️ Custom color map not applied — no color encoding field. Add a field to Color first.")
        
        if not changes:
            return "No changes specified. Provide mark_color, palette_name, or custom_colors."
        
        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        
        return (
            f"✅ Updated colors on worksheet **{params.worksheet_name}**\n\n"
            + "\n".join(f"- {c}" for c in changes) + "\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist this change."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# --- Tool: Create Combo Chart ---

@mcp.tool(
    name="tableau_create_combo_chart",
    annotations={
        "title": "Create Combo Chart (Dual Axis)",
        "readOnlyHint": False,
    },
)
async def tableau_create_combo_chart(params: CreateComboChartInput) -> str:
    """Create a new dual-axis combo chart worksheet.
    
    This constructs a worksheet with two measures on the rows shelf, 
    configured as a dual axis, with independent mark types and colors.
    """
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        
        ds, ds_caption = _find_datasource(tree, params.datasource_name)
        ds_name = ds.get("name", "")
        
        # Check worksheet name
        existing_names = [w.get("name", "") for w in root.findall(".//worksheet")]
        if params.worksheet_name in existing_names:
            return f"Error: Worksheet '{params.worksheet_name}' already exists."

        ws = etree.Element("worksheet", name=params.worksheet_name)
        worksheets_parent = root.find("worksheets")
        if worksheets_parent is None:
            worksheets_parent = etree.SubElement(root, "worksheets")
        worksheets_parent.append(ws)
        etree.SubElement(ws, "datasource-dependencies", datasource=ds_name)
        
        table = etree.SubElement(ws, "table")
        view = etree.SubElement(table, "view")
        datasources_view = etree.SubElement(view, "datasources")
        etree.SubElement(datasources_view, "datasource", caption=ds_caption, name=ds_name)

        # Resolve fields
        dim_refs = []
        for dim in params.dimensions:
            fd = _resolve_field_full(dim, ds, ds_name)
            if not fd:
                return f"Error: Dimension field '{dim}' could not be resolved."
            dim_refs.append(fd["qualified_name"])
            
        m1 = _resolve_field_full(params.measure_1, ds, ds_name)
        if not m1: return f"Error: Measure '{params.measure_1}' could not be resolved."
        
        m2 = _resolve_field_full(params.measure_2, ds, ds_name)
        if not m2: return f"Error: Measure '{params.measure_2}' could not be resolved."

        # Setup Panes (Dual Axis = 2 panes)
        panes = etree.SubElement(table, "panes")
        
        # Pane 1 (Primary axis)
        pane1 = etree.SubElement(panes, "pane", {"selection-relaxation-option": "selection-relaxation-allow"})
        etree.SubElement(pane1, "view")
        etree.SubElement(pane1, "mark", {"class": params.measure_1_mark})
        
        # Pane 2 (Secondary axis)
        pane2 = etree.SubElement(panes, "pane", {"id": "1", "selection-relaxation-option": "selection-relaxation-allow", "y-axis-name": m2["qualified_name"]})
        etree.SubElement(pane2, "view")
        etree.SubElement(pane2, "mark", {"class": params.measure_2_mark})

        # Style rule for colors
        style = etree.SubElement(ws, "style")
        if params.measure_1_color or params.measure_2_color:
            rule_mark = etree.SubElement(style, "style-rule", {"element": "mark"})
            if params.measure_1_color:
                etree.SubElement(rule_mark, "format", {"attr": "mark-color", "value": params.measure_1_color, "id": "0"})
            if params.measure_2_color:
                etree.SubElement(rule_mark, "format", {"attr": "mark-color", "value": params.measure_2_color, "id": "1"})

        # Rows and Cols
        rows = etree.SubElement(table, "rows")
        rows.text = f"{m1['qualified_name']}, {m2['qualified_name']}"
        
        cols = etree.SubElement(table, "cols")
        if dim_refs:
            cols.text = ", ".join(dim_refs)
            
        # Synchronization
        if params.synchronize_axes:
            # Add a style-rule for axes synchronization instead of table-level format if using multiple measures
            rule_axis = etree.SubElement(style, "style-rule", {"element": "axis"})
            etree.SubElement(rule_axis, "format", {"attr": "sync-axes", "value": "true"})

        # Window
        windows_parent = root.find("windows")
        if windows_parent is None:
            windows_parent = etree.SubElement(root, "windows")
        win = etree.SubElement(windows_parent, "window", {"class": "worksheet", "name": params.worksheet_name})
        win_viewpoints = etree.SubElement(win, "viewpoints")
        etree.SubElement(win_viewpoints, "viewpoint", {"name": m1["qualified_name"]})
        
        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"Successfully created combo chart '{params.worksheet_name}'.\n\n"
            f"- **Primary Measure:** {params.measure_1} ({params.measure_1_mark})\n"
            f"- **Secondary Measure:** {params.measure_2} ({params.measure_2_mark})\n"
            f"- **Synchronized:** {params.synchronize_axes}\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )

    except Exception as e:
        return f"Error creating combo chart: {type(e).__name__}: {e}"


# --- Tool: Build Layout Tree ---

@mcp.tool(
    name="tableau_build_layout_tree",
    annotations={
        "title": "Build Hierarchical Layout Tree",
        "readOnlyHint": False,
    },
)
async def tableau_build_layout_tree(params: BuildLayoutTreeInput) -> str:
    """Rebuild a dashboard's layout using a hierarchical tree structure.
    
    Replaces the entire <zones> structure of an existing dashboard with
    a nested tree of 'vert' and 'horz' containers, worksheets, and filters.
    """
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        
        dash = root.find(f".//dashboard[@name='{params.dashboard_name}']")
        if dash is None:
            return f"Error: Dashboard '{params.dashboard_name}' not found."
            
        old_zones = dash.find("zones")
        if old_zones is not None:
            dash.remove(old_zones)
            
        zones = etree.SubElement(dash, "zones")
        next_id = [1000] # Start high to avoid conflicts
        
        def _build_zone(node, parent, next_id_ref):
            zone_type = node.get("type", "vert")
            z = etree.SubElement(parent, "zone")
            z.set("id", str(next_id_ref[0]))
            next_id_ref[0] += 1
            
            # Width/Height optionally
            if "w" in node: z.set("w", str(node["w"]))
            if "h" in node: z.set("h", str(node["h"]))
            if "x" in node: z.set("x", str(node["x"]))
            if "y" in node: z.set("y", str(node["y"]))
            
            if zone_type in ("vert", "horz"):
                z.set("type-v2", "layout-flow")
                z.set("param", zone_type)
                for child in node.get("children", []):
                    _build_zone(child, z, next_id_ref)
            elif zone_type == "worksheet":
                z.set("type-v2", "layout-basic")
                if "name" in node:
                    z.set("name", node["name"])
            elif zone_type == "filter":
                z.set("type-v2", "filter")
                if "worksheet" in node: z.set("name", node["worksheet"])
                if "field" in node: z.set("param", f"[none:{node['field']}:nk]")
            elif zone_type == "text":
                z.set("type-v2", "text")
                fmt = etree.SubElement(z, "formatted-text")
                run = etree.SubElement(fmt, "run")
                run.text = node.get("text", "")
            else:
                z.set("type-v2", "empty")

        # Tree root should normally be a layout-flow
        _build_zone(params.layout_tree, zones, next_id)
        
        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"Successfully built layout tree for dashboard '{params.dashboard_name}'.\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )

    except Exception as e:
        return f"Error building layout tree: {type(e).__name__}: {e}"


# --- Tool: Apply Theme ---

@mcp.tool(
    name="tableau_apply_theme",
    annotations={
        "title": "Apply Corporate Theme",
        "readOnlyHint": False,
    },
)
async def tableau_apply_theme(params: ApplyThemeInput) -> str:
    """Apply a comprehensive visual theme across worksheets and dashboards.

    Performs a strict two-pass approach:
    1. **Purge** – removes all pre-existing background-color, band-color, and
       color format attrs from targeted style-rules so they don't override the
       new theme.
    2. **Inject** – writes fresh, DTD-compliant ``<format>`` tags under the
       correct ``<style-rule element='...'>`` elements.

    Only uses attribute values that Tableau's DTD accepts (no 'none', no
    'view-size', no 'font-color' – only 'color' for text).
    """
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        changes: list[str] = []

        # ── Helper: upsert a <format> inside a <style-rule> ──────────
        def _set_fmt(
            rule: etree._Element,
            attr: str,
            value: str,
            **extra: str,
        ) -> None:
            """Set a <format> tag, matching by attr + any extra qualifiers."""
            query = f"format[@attr='{attr}']"
            for k, v in extra.items():
                query += f"[@{k}='{v}']"
            fmt = rule.find(query)
            if fmt is None:
                props: dict[str, str] = {"attr": attr, "value": value}
                props.update(extra)
                etree.SubElement(rule, "format", props)
            else:
                fmt.set("value", value)

        # ── Select target worksheets ─────────────────────────────────
        all_ws = root.findall(".//worksheet")
        if params.worksheet_names:
            target_ws = [
                ws for ws in all_ws
                if ws.get("name") in params.worksheet_names
            ]
            if not target_ws:
                return (
                    f"Error: none of the requested worksheets "
                    f"({params.worksheet_names}) were found."
                )
        else:
            target_ws = all_ws

        ws_names_str = ", ".join(ws.get("name", "?") for ws in target_ws)

        # ── PASS 1: Purge old color formats ──────────────────────────
        purge_attrs = {"background-color", "band-color", "color"}
        for ws in target_ws:
            table = ws.find("table")
            if table is None:
                continue
            style = table.find("style")
            if style is None:
                continue
            for rule in style.findall("style-rule"):
                for fmt in list(rule.findall("format")):
                    if fmt.get("attr") in purge_attrs:
                        rule.remove(fmt)

        # ── PASS 2: Inject new styles ────────────────────────────────
        for ws in target_ws:
            table = ws.find("table")
            if table is None:
                continue
            style = table.find("style")
            if style is None:
                # style sits between view and panes
                view = table.find("view")
                idx = list(table).index(view) + 1 if view is not None else 0
                style = etree.Element("style")
                table.insert(idx, style)

            def _get_rule(element: str) -> etree._Element:
                r = style.find(f"style-rule[@element='{element}']")
                if r is None:
                    r = etree.SubElement(style, "style-rule", element=element)
                return r

            # 2a) Background colour on worksheet, pane, header, cell
            if params.background_color:
                bg = params.background_color
                for el in ("worksheet", "pane", "header", "cell"):
                    rule = _get_rule(el)
                    _set_fmt(rule, "background-color", bg)
                    if el in ("pane", "header", "cell"):
                        _set_fmt(rule, "background-color", bg, **{"data-class": "subtotal"})
                        _set_fmt(rule, "background-color", bg, **{"data-class": "total"})

            # 2b) Text colour
            if params.text_color:
                for el in ("cell", "pane", "label", "legend"):
                    _set_fmt(_get_rule(el), "color", params.text_color)

            # 2c) Header text colour & font
            if params.header_font_color:
                for el in ("header", "title"):
                    _set_fmt(_get_rule(el), "color", params.header_font_color)
            hf = params.header_font_family or params.font_family
            if hf:
                for el in ("header", "title"):
                    _set_fmt(_get_rule(el), "font-family", hf)

            # 2d) Global font family
            if params.font_family:
                _set_fmt(_get_rule("worksheet"), "font-family", params.font_family)

            # 2e) Hide gridlines
            if params.hide_gridlines:
                for el in ("gridline", "zeroline", "dropline", "refline", "axis"):
                    rule = _get_rule(el)
                    _set_fmt(rule, "stroke-size", "0")
                    _set_fmt(rule, "line-visibility", "off")
                td_rule = _get_rule("table-div")
                for scope in ("rows", "cols"):
                    _set_fmt(td_rule, "stroke-size", "0", scope=scope)
                    _set_fmt(td_rule, "line-visibility", "off", scope=scope)

            # 2f) Border colour
            if params.border_color:
                for el in ("cell", "header"):
                    rule = _get_rule(el)
                    _set_fmt(rule, "border-color", params.border_color)
                    _set_fmt(rule, "border-style", "solid")

            # 2g) Row banding
            if params.row_band_color:
                for el in ("pane", "header", "cell"):
                    _set_fmt(_get_rule(el), "band-color", params.row_band_color, scope="rows")
                _set_fmt(_get_rule("table"), "band-size", "1", scope="rows")

            # 2h) Mark colour
            if params.mark_color:
                _set_fmt(_get_rule("mark"), "mark-color", params.mark_color)

        # ── Mark palette (workbook-wide on colour encodings) ─────────
        if params.mark_palette:
            for enc in root.findall(".//encoding[@attr='color']"):
                if "palette" in enc.attrib:
                    enc.set("palette", params.mark_palette)
            changes.append(f"Mark Palette → {params.mark_palette}")

        # ── Dashboard background ─────────────────────────────────────
        if params.dashboard_background_color and params.dashboard_name:
            dash = root.find(f".//dashboard[@name='{params.dashboard_name}']")
            if dash is not None:
                ds = dash.find("style")
                if ds is None:
                    ds = etree.Element("style")
                    dash.insert(0, ds)
                dr = ds.find("style-rule[@element='dashboard']")
                if dr is None:
                    dr = etree.SubElement(ds, "style-rule", element="dashboard")
                _set_fmt(dr, "background-color", params.dashboard_background_color)
                changes.append(f"Dashboard BG → {params.dashboard_background_color}")

        # ── Build change report ──────────────────────────────────────
        if params.background_color:
            changes.append(f"Background → {params.background_color}")
        if params.text_color:
            changes.append(f"Text → {params.text_color}")
        if params.header_font_color:
            changes.append(f"Header Text → {params.header_font_color}")
        if params.font_family:
            changes.append(f"Font → {params.font_family}")
        if params.hide_gridlines:
            changes.append("Gridlines → hidden")
        if params.border_color:
            changes.append(f"Borders → {params.border_color}")
        if params.row_band_color:
            changes.append(f"Row Band → {params.row_band_color}")
        if params.mark_color:
            changes.append(f"Mark Colour → {params.mark_color}")

        if not changes:
            return "No theme properties were provided."

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"Successfully applied theme **{params.theme_name}** "
            f"to {len(target_ws)} worksheet(s): {ws_names_str}\n\n"
            + "\n".join(f"- {c}" for c in changes) + "\n\n"
            "**Important:** Call `tableau_save_workbook` to persist."
        )

    except Exception as e:
        return f"Error applying theme: {type(e).__name__}: {e}"


# =============================================================================
# Tool #39: Create Dashboard
# =============================================================================

class DashboardZoneInput(BaseModel):
    worksheet_name: str = Field(..., description="Name of existing worksheet to place")
    x: int = Field(default=0, description="X position (0-100000 range, Tableau units)")
    y: int = Field(default=0, description="Y position (0-100000 range)")
    w: int = Field(default=100000, description="Width (0-100000 range)")
    h: int = Field(default=100000, description="Height (0-100000 range)")

class CreateDashboardInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    dashboard_name: str = Field(..., description="Name for the new dashboard", min_length=1)
    width: int = Field(default=1200, description="Dashboard width in pixels")
    height: int = Field(default=900, description="Dashboard height in pixels")
    worksheets: List[DashboardZoneInput] = Field(default=[], description="List of worksheets to place on dashboard with positions")
    layout: str = Field(default="vertical", description="Auto-layout mode: 'vertical' (stack top-to-bottom), 'horizontal' (side-by-side), 'custom' (use x/y/w/h from each zone)")
    title: Optional[str] = Field(default=None, description="Dashboard title text")
    show_title: bool = Field(default=True, description="Show the dashboard title")

@mcp.tool(
    name="tableau_create_dashboard",
    description=(
        "Create a new dashboard with worksheet placements. "
        "Supports vertical stacking, horizontal side-by-side, or custom positioning. "
        "Worksheets must already exist in the workbook."
    )
)
async def tableau_create_dashboard(params: CreateDashboardInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        nsmap = {"user": "http://www.tableausoftware.com/xml/user"}
        
        # Check if dashboard name already exists
        for d in root.findall(".//dashboard"):
            if d.get("name") == params.dashboard_name:
                return f"Error: Dashboard '{params.dashboard_name}' already exists."
        
        # Validate worksheets exist
        existing_ws = {ws.get("name") for ws in root.findall(".//worksheet")}
        for wz in params.worksheets:
            if wz.worksheet_name not in existing_ws:
                return f"Error: Worksheet '{wz.worksheet_name}' not found. Available: {', '.join(existing_ws)}"
        
        # Find dashboards container
        dashboards_container = root.find(".//dashboards")
        if dashboards_container is None:
            dashboards_container = etree.SubElement(root, "dashboards")
        
        # Create dashboard element
        dash = etree.SubElement(dashboards_container, "dashboard", nsmap=nsmap)
        dash.set("name", params.dashboard_name)
        dash.set("enable-sort-zone-taborder", "true")
        
        # Layout options (title)
        if params.title and params.show_title:
            lo = etree.SubElement(dash, "layout-options")
            title_elem = etree.SubElement(lo, "title")
            ft = etree.SubElement(title_elem, "formatted-text")
            run = etree.SubElement(ft, "run")
            run.set("fontalignment", "0")
            run.text = params.title
        
        # Style
        etree.SubElement(dash, "style")
        
        # Size
        size = etree.SubElement(dash, "size")
        size.set("maxheight", str(params.height))
        size.set("maxwidth", str(params.width))
        size.set("minheight", str(params.height))
        size.set("minwidth", str(params.width))
        
        # Empty datasources and datasource dependencies required by the DTD
        etree.SubElement(dash, "datasources")
        
        # Build zone hierarchy
        zones = etree.SubElement(dash, "zones")
        
        # Root zone (always id=2, type-v2=layout-basic, covers full area)
        zone_id_counter = 2
        root_zone = etree.SubElement(zones, "zone")
        root_zone.set("h", "100000")
        root_zone.set("id", str(zone_id_counter))
        root_zone.set("type-v2", "layout-basic")
        root_zone.set("w", "100000")
        root_zone.set("x", "0")
        root_zone.set("y", "0")
        zone_id_counter += 1
        
        if not params.worksheets:
            # Empty dashboard with just title zone
            if params.show_title:
                title_zone = etree.SubElement(root_zone, "zone")
                title_zone.set("h", "8000")
                title_zone.set("id", str(zone_id_counter))
                title_zone.set("type-v2", "title")
                title_zone.set("w", "100000")
                title_zone.set("x", "0")
                title_zone.set("y", "0")
                zone_id_counter += 1
        else:
            # Create flow container based on layout
            if params.layout in ("vertical", "horizontal"):
                flow_zone = etree.SubElement(root_zone, "zone")
                flow_zone.set("h", "100000")
                flow_zone.set("id", str(zone_id_counter))
                flow_dir = "vert" if params.layout == "vertical" else "horz"
                flow_zone.set("param", flow_dir)
                flow_zone.set("type-v2", "layout-flow")
                flow_zone.set("w", "100000")
                flow_zone.set("x", "0")
                flow_zone.set("y", "0")
                zone_id_counter += 1
                
                # Title zone at top
                if params.show_title:
                    title_zone = etree.SubElement(flow_zone, "zone")
                    title_zone.set("h", "6000")
                    title_zone.set("id", str(zone_id_counter))
                    title_zone.set("type-v2", "title")
                    title_zone.set("w", "100000")
                    title_zone.set("x", "0")
                    title_zone.set("y", "0")
                    zone_id_counter += 1
                
                # Auto-calculate positions
                n = len(params.worksheets)
                for i, wz in enumerate(params.worksheets):
                    ws_zone = etree.SubElement(flow_zone, "zone")
                    
                    if params.layout == "vertical":
                        zone_h = (94000 if params.show_title else 100000) // n
                        ws_zone.set("h", str(zone_h))
                        ws_zone.set("w", "100000")
                        ws_zone.set("x", "0")
                        ws_zone.set("y", str(i * zone_h + (6000 if params.show_title else 0)))
                    else:
                        zone_w = 100000 // n
                        ws_zone.set("h", "94000" if params.show_title else "100000")
                        ws_zone.set("w", str(zone_w))
                        ws_zone.set("x", str(i * zone_w))
                        ws_zone.set("y", "6000" if params.show_title else "0")
                    
                    ws_zone.set("id", str(zone_id_counter))
                    ws_zone.set("name", wz.worksheet_name)
                    zone_id_counter += 1
            
            elif params.layout == "custom":
                # Title zone
                if params.show_title:
                    title_zone = etree.SubElement(root_zone, "zone")
                    title_zone.set("h", "6000")
                    title_zone.set("id", str(zone_id_counter))
                    title_zone.set("type-v2", "title")
                    title_zone.set("w", "100000")
                    title_zone.set("x", "0")
                    title_zone.set("y", "0")
                    zone_id_counter += 1
                
                # Place each worksheet at custom position
                for wz in params.worksheets:
                    ws_zone = etree.SubElement(root_zone, "zone")
                    ws_zone.set("h", str(wz.h))
                    ws_zone.set("id", str(zone_id_counter))
                    ws_zone.set("name", wz.worksheet_name)
                    ws_zone.set("w", str(wz.w))
                    ws_zone.set("x", str(wz.x))
                    ws_zone.set("y", str(wz.y))
                    zone_id_counter += 1
        
        # Add device layouts (optional but standard)
        device_layouts = etree.SubElement(dash, "devicelayouts")
        phone = etree.SubElement(device_layouts, "devicelayout")
        phone.set("name", "Phone")
        phone_size = etree.SubElement(phone, "size")
        phone_size.set("sizing-mode", "vscroll")
        
        # Dashboard Simple ID
        import uuid
        dash_sid = etree.SubElement(dash, "simple-id")
        dash_sid.set("uuid", "{" + str(uuid.uuid4()).upper() + "}")
        
        # Create dashboard window
        windows = root.find(".//windows")
        if windows is not None:
            win = etree.SubElement(windows, "window")
            win.set("class", "dashboard")
            win.set("name", params.dashboard_name)
            
            # Add viewpoints (always required by DTD sequence)
            viewpoints = etree.SubElement(win, "viewpoints")
            if params.worksheets:
                for wz in params.worksheets:
                    vp = etree.SubElement(viewpoints, "viewpoint")
                    vp.set("name", wz.worksheet_name)
                    
            # DTD requires: (viewpoints, active, device-preview, simple-id)
            active = etree.SubElement(win, "active")
            active.set("id", "-1")
            
            # device-preview
            etree.SubElement(win, "device-preview")
            
            # Simple ID (must be the VERY LAST child of window before the closing tag,
            # but currently Tableau places simple-id on the window element itself)
            import uuid
            simple_id = etree.SubElement(win, "simple-id")
            simple_id.set("uuid", "{" + str(uuid.uuid4()).upper() + "}")
        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        
        ws_list = ", ".join(wz.worksheet_name for wz in params.worksheets) or "none"
        return (
            f"✅ Created dashboard **{params.dashboard_name}**\n\n"
            f"**Size:** {params.width} × {params.height}\n"
            f"**Layout:** {params.layout}\n"
            f"**Worksheets:** {ws_list}\n"
            f"**Zones created:** {zone_id_counter - 2}\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist this change."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #40: Duplicate Worksheet
# =============================================================================

class DuplicateWorksheetInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    source_worksheet: str = Field(..., description="Name of the worksheet to clone")
    new_name: str = Field(..., description="Name for the duplicated worksheet", min_length=1)
    hidden: bool = Field(default=True, description="Whether the new worksheet window is hidden (used in dashboards)")

@mcp.tool(
    name="tableau_duplicate_worksheet",
    description="Clone an existing worksheet to create a copy. Useful for creating variations of a chart with different filters or encodings."
)
async def tableau_duplicate_worksheet(params: DuplicateWorksheetInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        
        # Check new name doesn't exist
        for ws in root.findall(".//worksheet"):
            if ws.get("name") == params.new_name:
                return f"Error: Worksheet '{params.new_name}' already exists."
        
        # Find source worksheet
        source_ws = None
        for ws in root.findall(".//worksheet"):
            if ws.get("name") == params.source_worksheet:
                source_ws = ws
                break
        
        if source_ws is None:
            avail = [ws.get("name") for ws in root.findall(".//worksheet")]
            return f"Error: Worksheet '{params.source_worksheet}' not found.\nAvailable: {', '.join(avail)}"
        
        # Deep copy the worksheet
        import copy
        new_ws = copy.deepcopy(source_ws)
        new_ws.set("name", params.new_name)
        
        # Insert after source worksheet
        parent = source_ws.getparent()
        idx = list(parent).index(source_ws)
        parent.insert(idx + 1, new_ws)
        
        # Create window entry for the new worksheet
        windows = root.find(".//windows")
        if windows is not None:
            # Find source window for reference
            source_win = None
            for win in windows.findall("window"):
                if win.get("name") == params.source_worksheet:
                    source_win = win
                    break
            
            if source_win is not None:
                new_win = copy.deepcopy(source_win)
            else:
                new_win = etree.SubElement(windows, "window")
                new_win.set("class", "worksheet")
            
            new_win.set("name", params.new_name)
            if params.hidden:
                new_win.set("hidden", "true")
            elif "hidden" in new_win.attrib:
                del new_win.attrib["hidden"]
            
            # Generate new UUID for simple-id
            import uuid
            simple_id = new_win.find("simple-id")
            if simple_id is not None:
                simple_id.set("uuid", "{" + str(uuid.uuid4()).upper() + "}")
            else:
                simple_id = etree.SubElement(new_win, "simple-id")
                simple_id.set("uuid", "{" + str(uuid.uuid4()).upper() + "}")
            
            if source_win is not None:
                idx = list(windows).index(source_win)
                windows.insert(idx + 1, new_win)
            else:
                windows.append(new_win)
        
        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        
        return (
            f"✅ Duplicated worksheet **{params.source_worksheet}** → **{params.new_name}**\n\n"
            f"The new worksheet is an exact copy with all shelves, encodings, and filters.\n"
            f"You can now modify it using other tools.\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist this change."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #41: Modify Worksheet (change mark type, add/remove encodings)
# =============================================================================

class ModifyWorksheetInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name of the worksheet to modify")
    mark_type: Optional[str] = Field(default=None, description="New mark type: Automatic, Bar, Line, Area, Circle, Square, Shape, Pie, Gantt Bar, Text, Map")
    title: Optional[str] = Field(default=None, description="New worksheet title text (use '' to clear title)")
    add_rows: Optional[List[str]] = Field(default=None, description="Field names to ADD to Rows shelf")
    add_cols: Optional[List[str]] = Field(default=None, description="Field names to ADD to Columns shelf")
    clear_rows: bool = Field(default=False, description="Clear all fields from Rows shelf before adding new ones")
    clear_cols: bool = Field(default=False, description="Clear all fields from Columns shelf before adding new ones")
    datasource_name: Optional[str] = Field(default=None, description="Datasource name (auto if only one)")

@mcp.tool(
    name="tableau_modify_worksheet",
    description=(
        "Modify an existing worksheet: change mark type, update title, "
        "add fields to Rows/Columns shelves, or clear shelves."
    )
)
async def tableau_modify_worksheet(params: ModifyWorksheetInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        nsmap = {"user": "http://www.tableausoftware.com/xml/user"}
        
        # Find worksheet
        ws = None
        for w in root.findall(".//worksheet"):
            if w.get("name") == params.worksheet_name:
                ws = w
                break
        if ws is None:
            avail = [w.get("name") for w in root.findall(".//worksheet")]
            return f"Error: Worksheet '{params.worksheet_name}' not found.\nAvailable: {', '.join(avail)}"
        
        table = ws.find(".//table")
        if table is None:
            return "Error: No table element in worksheet."
        
        view = table.find("view")
        if view is None:
            return "Error: No view element in worksheet."
        
        changes = []
        
        # 1. Change mark type
        if params.mark_type:
            valid_marks = {
                "Automatic": "Automatic", "Bar": "Bar", "Line": "Line",
                "Area": "Area", "Circle": "Circle", "Square": "Square",
                "Shape": "Shape", "Pie": "Pie", "Gantt Bar": "Gantt Bar",
                "Text": "Text", "Map": "Map"
            }
            if params.mark_type not in valid_marks:
                return f"Error: Invalid mark type '{params.mark_type}'. Valid: {', '.join(valid_marks)}"
            
            mark = table.find(".//mark")
            if mark is None:
                # Find pane and add mark
                panes = table.findall(".//pane")
                if panes:
                    mark = etree.SubElement(panes[0], "mark")
            
            if mark is not None:
                mark.set("class", valid_marks[params.mark_type])
                changes.append(f"Mark type → {params.mark_type}")
        
        # 2. Change title
        if params.title is not None:
            # Find or create title element in layout
            layout = ws.find(".//layout")
            if layout is None:
                layout = etree.SubElement(ws, "layout")
            
            # Update title
            title_elem = layout.find("title")
            if params.title == "":
                # Clear title
                if title_elem is not None:
                    layout.remove(title_elem)
                changes.append("Title cleared")
            else:
                if title_elem is None:
                    title_elem = etree.SubElement(layout, "title")
                
                # Clear existing content
                for child in list(title_elem):
                    title_elem.remove(child)
                
                ft = etree.SubElement(title_elem, "formatted-text")
                run = etree.SubElement(ft, "run")
                run.text = params.title
                changes.append(f"Title → '{params.title}'")
        
        # 3. Handle Rows/Cols modifications
        if params.add_rows or params.add_cols or params.clear_rows or params.clear_cols:
            # Find datasource for field resolution
            datasources = root.findall(".//datasource[@caption]")
            if not datasources:
                datasources = [d for d in root.findall(".//datasource") if d.get("name", "").startswith("federated.")]
            
            ds = None
            if params.datasource_name:
                for d in datasources:
                    if d.get("caption") == params.datasource_name or d.get("name") == params.datasource_name:
                        ds = d
                        break
            elif len(datasources) >= 1:
                ds = datasources[0]
            
            if ds is None:
                return "Error: Could not find datasource."
            
            ds_name = ds.get("name")
            
            # Build field lookup
            field_map = {}
            for col in ds.findall(".//column"):
                caption = col.get("caption", "")
                name = col.get("name", "").strip("[]")
                datatype = col.get("datatype", "string")
                role = col.get("role", "dimension")
                is_calc = col.find("calculation") is not None
                
                key = caption if caption else name
                field_map[key] = {"name": name, "datatype": datatype, "role": role, "is_calc": is_calc}
            
            def _resolve_field_ref(field_name):
                """Resolve field name to qualified shelf reference."""
                info = field_map.get(field_name)
                if not info:
                    return None
                
                col_name = info["name"]
                role = info["role"]
                is_calc = info["is_calc"]
                datatype = info["datatype"]
                
                if role == "measure" or datatype in ("real", "integer"):
                    if is_calc:
                        return f"[{ds_name}].[usr:{col_name}:qk]"
                    else:
                        return f"[{ds_name}].[sum:{col_name}:qk]"
                else:
                    return f"[{ds_name}].[none:{col_name}:nk]"
            
            # Modify Rows
            rows = view.find("datasources/../../..//rows") if view.find("rows") is None else view.find("rows")
            # Rows is actually at table level as direct child or rows text
            rows_elem = table.find("rows")
            cols_elem = table.find("cols")
            
            if params.clear_rows and rows_elem is not None:
                rows_elem.text = ""
                changes.append("Rows cleared")
            
            if params.clear_cols and cols_elem is not None:
                cols_elem.text = ""
                changes.append("Columns cleared")
            
            if params.add_rows:
                if rows_elem is None:
                    rows_elem = etree.SubElement(table, "rows")
                    rows_elem.text = ""
                
                current = rows_elem.text.strip() if rows_elem.text else ""
                new_refs = []
                for f in params.add_rows:
                    ref = _resolve_field_ref(f)
                    if ref:
                        new_refs.append(ref)
                    else:
                        return f"Error: Field '{f}' not found in datasource."
                
                if current:
                    rows_elem.text = current + " " + " ".join(new_refs)
                else:
                    rows_elem.text = " ".join(new_refs)
                changes.append(f"Added to Rows: {', '.join(params.add_rows)}")
            
            if params.add_cols:
                if cols_elem is None:
                    cols_elem = etree.SubElement(table, "cols")
                    cols_elem.text = ""
                
                current = cols_elem.text.strip() if cols_elem.text else ""
                new_refs = []
                for f in params.add_cols:
                    ref = _resolve_field_ref(f)
                    if ref:
                        new_refs.append(ref)
                    else:
                        return f"Error: Field '{f}' not found in datasource."
                
                if current:
                    cols_elem.text = current + " " + " ".join(new_refs)
                else:
                    cols_elem.text = " ".join(new_refs)
                changes.append(f"Added to Columns: {', '.join(params.add_cols)}")
        
        if not changes:
            return "No changes specified. Provide mark_type, title, add_rows, add_cols, clear_rows, or clear_cols."
        
        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        
        return (
            f"✅ Modified worksheet **{params.worksheet_name}**\n\n"
            f"**Changes:**\n" + "\n".join(f"- {c}" for c in changes) + "\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist this change."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #42: Add Encoding (Color/Size/Label/Detail/Shape/Tooltip)
# =============================================================================

class AddEncodingInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name of the worksheet")
    encoding_type: str = Field(..., description="Encoding type: 'color', 'size', 'label', 'detail', 'tooltip', 'shape', 'text'")
    field_name: str = Field(..., description="Field to place on the encoding shelf (e.g., 'Profit', 'Category')")
    aggregation: Optional[str] = Field(default=None, description="Aggregation: 'sum', 'avg', 'min', 'max', 'count', 'countd', 'median', 'none'. Auto-detected if omitted.")
    datasource_name: Optional[str] = Field(default=None, description="Datasource name (auto-detects from worksheet)")

@mcp.tool(
    name="tableau_add_encoding",
    description=(
        "Add a field to a worksheet encoding shelf (Color, Size, Label, Detail, Tooltip, Shape). "
        "This places a field on the marks card for visual encoding."
    )
)
async def tableau_add_encoding(params: AddEncodingInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        
        # Find worksheet
        ws = None
        for w in root.findall(".//worksheet"):
            if w.get("name") == params.worksheet_name:
                ws = w
                break
        if ws is None:
            return f"Error: Worksheet '{params.worksheet_name}' not found."
        
        table = ws.find(".//table")
        if table is None:
            return "Error: No table element in worksheet."
        
        # Find datasource
        ds, ds_name = _find_ws_datasource(root, ws, params.datasource_name)
        
        # Find the field column
        field_col = _find_column_in_ds(ds, params.field_name)
        if field_col is None:
            avail = [col.get("caption", "") or col.get("name", "").strip("[]") 
                     for col in ds.findall("column") if col.get("role")]
            return f"Error: Field '{params.field_name}' not found.\nAvailable: {', '.join(avail[:20])}"
        
        col_name = field_col.get("name", "").strip("[]")
        role = field_col.get("role", "dimension")
        
        # Determine aggregation and build qualified reference
        if role == "measure":
            agg = (params.aggregation or "sum").lower()
            agg_map = {"sum": "sum", "avg": "avg", "min": "min", "max": "max", 
                       "count": "cnt", "countd": "cntd", "median": "med", "none": "none"}
            agg_prefix = agg_map.get(agg, "sum")
            qualified = f"[{ds_name}].[{agg_prefix}:{col_name}:qk]"
        else:
            qualified = f"[{ds_name}].[none:{col_name}:nk]"
        
        # Find or create pane and encodings
        pane = table.find(".//pane")
        if pane is None:
            pane = etree.SubElement(table, "pane")
        
        encodings = pane.find("encodings")
        if encodings is None:
            encodings = etree.SubElement(pane, "encodings")
        
        # Check if encoding type already exists, replace it
        enc_type = params.encoding_type.lower()
        valid_types = ("color", "size", "label", "detail", "tooltip", "shape", "text")
        if enc_type not in valid_types:
            return f"Error: Invalid encoding type '{enc_type}'. Use: {', '.join(valid_types)}"
        
        for existing in encodings.findall("encoding"):
            if existing.get("attr") == enc_type:
                encodings.remove(existing)
        
        # Add new encoding
        enc_elem = etree.SubElement(encodings, "encoding")
        enc_elem.set("attr", enc_type)
        enc_elem.set("column", qualified)
        if enc_type == "color" and role == "measure":
            enc_elem.set("type", "ordered-sequential")
        
        # Ensure datasource-dependencies includes this column
        view = table.find("view")
        if view is not None:
            dep = None
            for d in view.findall("datasource-dependencies"):
                if d.get("datasource") == ds_name:
                    dep = d
                    break
            if dep is None:
                dep = etree.SubElement(view, "datasource-dependencies")
                dep.set("datasource", ds_name)
            
            # Add column definition if not present
            col_exists = False
            for c in dep.findall("column"):
                if c.get("name") == f"[{col_name}]":
                    col_exists = True
                    break
            if not col_exists:
                col_def = etree.SubElement(dep, "column")
                col_def.set("datatype", field_col.get("datatype", "string"))
                col_def.set("name", f"[{col_name}]")
                col_def.set("role", role)
                col_def.set("type", "quantitative" if role == "measure" else "nominal")
            
            # Add column-instance if not present
            inst_name = qualified.split("].[")[1].rstrip("]") if "].[" in qualified else ""
            inst_exists = any(ci.get("name") == f"[{inst_name}]" 
                           for ci in dep.findall("column-instance"))
            if not inst_exists and inst_name:
                ci = etree.SubElement(dep, "column-instance")
                ci.set("column", f"[{col_name}]")
                if role == "measure":
                    agg_upper = (params.aggregation or "sum").capitalize()
                    ci.set("derivation", agg_upper if agg_upper != "None" else "None")
                else:
                    ci.set("derivation", "None")
                ci.set("name", f"[{inst_name}]")
                ci.set("pivot", "key")
                ci.set("type", "quantitative" if role == "measure" else "nominal")
        
        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        
        return (
            f"✅ Added **{enc_type}** encoding to worksheet **{params.worksheet_name}**\n\n"
            f"**Field:** {params.field_name}\n"
            f"**Reference:** `{qualified}`\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist this change."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #43: Remove Encoding
# =============================================================================

class RemoveEncodingInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name of the worksheet")
    encoding_type: str = Field(..., description="Encoding to remove: 'color', 'size', 'label', 'detail', 'tooltip', 'shape', 'text'")

@mcp.tool(
    name="tableau_remove_encoding",
    description="Remove a field from a worksheet encoding shelf (Color, Size, Label, Detail, Tooltip, Shape)."
)
async def tableau_remove_encoding(params: RemoveEncodingInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        
        ws = None
        for w in root.findall(".//worksheet"):
            if w.get("name") == params.worksheet_name:
                ws = w
                break
        if ws is None:
            return f"Error: Worksheet '{params.worksheet_name}' not found."
        
        removed = False
        for pane in ws.findall(".//pane"):
            encodings = pane.find("encodings")
            if encodings is not None:
                for enc in encodings.findall("encoding"):
                    if enc.get("attr") == params.encoding_type.lower():
                        encodings.remove(enc)
                        removed = True
        
        if not removed:
            return f"No '{params.encoding_type}' encoding found on worksheet '{params.worksheet_name}'."
        
        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Removed **{params.encoding_type}** encoding from **{params.worksheet_name}**\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist this change."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #44: Add Reference Line
# =============================================================================

class AddReferenceLineInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name of the worksheet")
    axis_field: str = Field(..., description="Field on the axis to attach to (e.g., 'Sales')")
    formula: str = Field(default="average", description="Formula: 'average', 'median', 'min', 'max', 'sum', 'total', 'custom'")
    custom_value: Optional[float] = Field(default=None, description="For 'custom': the fixed value for the line")
    label_type: str = Field(default="automatic", description="Label: 'automatic', 'custom', 'value', 'computation', 'none'")
    label_text: Optional[str] = Field(default=None, description="Custom label text (use <Value> for computed value)")
    scope: str = Field(default="per-table", description="Scope: 'per-table', 'per-pane', 'per-cell'")
    line_color: Optional[str] = Field(default=None, description="Line color hex (e.g., '#ff0000')")
    fill_above: Optional[str] = Field(default=None, description="Fill color above line (hex). Use '#00000000' for transparent.")
    fill_below: Optional[str] = Field(default=None, description="Fill color below line (hex). Use '#00000000' for transparent.")
    datasource_name: Optional[str] = Field(default=None, description="Datasource name (auto-detects)")

@mcp.tool(
    name="tableau_add_reference_line",
    description=(
        "Add a reference line, band, or distribution to a worksheet axis. "
        "Supports average, median, min, max, constant lines and fill bands."
    )
)
async def tableau_add_reference_line(params: AddReferenceLineInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        
        ws = None
        for w in root.findall(".//worksheet"):
            if w.get("name") == params.worksheet_name:
                ws = w
                break
        if ws is None:
            return f"Error: Worksheet '{params.worksheet_name}' not found."
        
        table = ws.find(".//table")
        if table is None:
            return "Error: No table element."
        
        ds, ds_name = _find_ws_datasource(root, ws, params.datasource_name)
        
        # Resolve axis field
        field_col = _find_column_in_ds(ds, params.axis_field)
        if field_col is None:
            return f"Error: Field '{params.axis_field}' not found."
        
        col_name = field_col.get("name", "").strip("[]")
        role = field_col.get("role", "measure")
        axis_qualified = f"[{ds_name}].[sum:{col_name}:qk]"
        
        # Count existing reference lines for unique ID
        existing = ws.findall(".//reference-line")
        ref_id = f"refline{len(existing)}"
        
        # Build reference-line element
        view = table.find("view")
        if view is None:
            view = etree.SubElement(table, "view")
        
        rl = etree.SubElement(view, "reference-line")
        rl.set("axis-column", axis_qualified)
        rl.set("enable-instant-analytics", "true")
        rl.set("formula", params.formula if params.formula != "custom" else "average")
        rl.set("id", ref_id)
        rl.set("label-type", params.label_type)
        rl.set("scope", params.scope)
        rl.set("value-column", axis_qualified)
        rl.set("z-order", str(len(existing) + 1))
        
        if params.label_text:
            rl.set("label", params.label_text)
            rl.set("label-type", "custom")
        
        if params.fill_above:
            rl.set("fill-above", params.fill_above)
        if params.fill_below:
            rl.set("fill-below", params.fill_below)
        
        # Style the line color in style-rule
        if params.line_color:
            style = ws.find("style")
            if style is None:
                style = etree.SubElement(ws, "style")
            refline_rule = None
            for rule in style.findall("style-rule"):
                if rule.get("element") == "refline":
                    refline_rule = rule
                    break
            if refline_rule is None:
                refline_rule = etree.SubElement(style, "style-rule")
                refline_rule.set("element", "refline")
            fmt = etree.SubElement(refline_rule, "format")
            fmt.set("attr", "stroke-color")
            fmt.set("id", ref_id)
            fmt.set("value", params.line_color)
        
        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        
        return (
            f"✅ Added reference line to **{params.worksheet_name}**\n\n"
            f"**Axis:** {params.axis_field}\n"
            f"**Formula:** {params.formula}\n"
            f"**Scope:** {params.scope}\n"
            f"**ID:** {ref_id}\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist this change."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #45: Set Axis Properties
# =============================================================================

class SetAxisInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name of the worksheet")
    field_name: Optional[str] = Field(default=None, description="Field whose axis to configure (e.g., 'Sales'). If None, configures all axes.")
    title: Optional[str] = Field(default=None, description="Axis title (empty string '' to hide)")
    subtitle: Optional[str] = Field(default=None, description="Axis subtitle")
    fixed_range_min: Optional[float] = Field(default=None, description="Fixed axis minimum value")
    fixed_range_max: Optional[float] = Field(default=None, description="Fixed axis maximum value")
    hide_axis: Optional[bool] = Field(default=None, description="Hide the entire axis")
    hide_gridlines: Optional[bool] = Field(default=None, description="Hide gridlines")
    tick_color: Optional[str] = Field(default=None, description="Tick mark color (hex)")

@mcp.tool(
    name="tableau_set_axis",
    description="Configure axis properties: title, subtitle, range, visibility, gridlines, and tick marks."
)
async def tableau_set_axis(params: SetAxisInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        
        ws = None
        for w in root.findall(".//worksheet"):
            if w.get("name") == params.worksheet_name:
                ws = w
                break
        if ws is None:
            return f"Error: Worksheet '{params.worksheet_name}' not found."
        
        changes = []
        
        # Find or create style
        style = ws.find("style")
        if style is None:
            style = etree.SubElement(ws, "style")
        
        # Find or create axis style-rule
        axis_rule = None
        for rule in style.findall("style-rule"):
            if rule.get("element") == "axis":
                axis_rule = rule
                break
        if axis_rule is None:
            axis_rule = etree.SubElement(style, "style-rule")
            axis_rule.set("element", "axis")
        
        def set_format(rule, attr, value):
            """Set or update a format attribute in a style-rule."""
            for fmt in rule.findall("format"):
                if fmt.get("attr") == attr:
                    fmt.set("value", str(value))
                    return
            fmt = etree.SubElement(rule, "format")
            fmt.set("attr", attr)
            fmt.set("value", str(value))
        
        if params.title is not None:
            set_format(axis_rule, "title", params.title)
            changes.append(f"Title → '{params.title}'" if params.title else "Title hidden")
        
        if params.subtitle is not None:
            set_format(axis_rule, "subtitle", params.subtitle)
            set_format(axis_rule, "auto-subtitle", "false")
            changes.append(f"Subtitle → '{params.subtitle}'")
        
        if params.hide_axis is not None:
            set_format(axis_rule, "display", "false" if params.hide_axis else "true")
            changes.append(f"Axis {'hidden' if params.hide_axis else 'shown'}")
        
        if params.hide_gridlines is not None:
            set_format(axis_rule, "line-visibility", "off" if params.hide_gridlines else "on")
            changes.append(f"Gridlines {'hidden' if params.hide_gridlines else 'shown'}")
        
        if params.tick_color:
            set_format(axis_rule, "tick-color", params.tick_color)
            changes.append(f"Tick color → {params.tick_color}")
        
        # Handle fixed axis range
        if params.fixed_range_min is not None or params.fixed_range_max is not None:
            table = ws.find(".//table")
            if table is not None:
                view = table.find("view")
                if view is None:
                    view = etree.SubElement(table, "view")
                
                # Find the field to set range on
                if params.field_name:
                    ds, ds_name = _find_ws_datasource(root, ws)
                    field_col = _find_column_in_ds(ds, params.field_name)
                    if field_col:
                        col_name = field_col.get("name", "").strip("[]")
                        range_col = f"[{ds_name}].[sum:{col_name}:qk]"
                        
                        # Find or create range element
                        range_elem = None
                        for r in view.findall("range"):
                            if r.get("column") == range_col:
                                range_elem = r
                                break
                        if range_elem is None:
                            range_elem = etree.SubElement(view, "range")
                            range_elem.set("column", range_col)
                        
                        if params.fixed_range_min is not None:
                            range_elem.set("min", str(params.fixed_range_min))
                            changes.append(f"Range min → {params.fixed_range_min}")
                        if params.fixed_range_max is not None:
                            range_elem.set("max", str(params.fixed_range_max))
                            changes.append(f"Range max → {params.fixed_range_max}")
        
        if not changes:
            return "No axis changes specified."
        
        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Updated axis on **{params.worksheet_name}**\n\n"
            + "\n".join(f"- {c}" for c in changes) + "\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist this change."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #46: Set Worksheet Format (font, background, borders)
# =============================================================================

class SetWorksheetFormatInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name of the worksheet")
    background_color: Optional[str] = Field(default=None, description="Worksheet background color (hex, e.g., '#f5f5f5')")
    font_name: Optional[str] = Field(default=None, description="Font name for all text (e.g., 'Tableau Book', 'Arial')")
    font_size: Optional[str] = Field(default=None, description="Font size (e.g., '10', '12')")
    font_color: Optional[str] = Field(default=None, description="Font color (hex)")
    header_font_size: Optional[str] = Field(default=None, description="Header font size")
    header_font_color: Optional[str] = Field(default=None, description="Header font color (hex)")
    mark_transparency: Optional[int] = Field(default=None, description="Mark transparency 0-255 (255=opaque)")
    mark_border_color: Optional[str] = Field(default=None, description="Mark border/stroke color (hex)")
    row_band_color: Optional[str] = Field(default=None, description="Alternating row band color (hex)")
    border_color: Optional[str] = Field(default=None, description="Cell border color (hex)")
    border_style: Optional[str] = Field(default=None, description="Border style: 'none', 'thin', 'medium'")

@mcp.tool(
    name="tableau_set_worksheet_format",
    description=(
        "Set worksheet visual formatting: background color, fonts, mark transparency, "
        "borders, row banding. Applies to the worksheet's style rules."
    )
)
async def tableau_set_worksheet_format(params: SetWorksheetFormatInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        
        ws = None
        for w in root.findall(".//worksheet"):
            if w.get("name") == params.worksheet_name:
                ws = w
                break
        if ws is None:
            return f"Error: Worksheet '{params.worksheet_name}' not found."
        
        style = ws.find("style")
        if style is None:
            style = etree.SubElement(ws, "style")
        
        def get_or_create_rule(element_name):
            for rule in style.findall("style-rule"):
                if rule.get("element") == element_name:
                    return rule
            rule = etree.SubElement(style, "style-rule")
            rule.set("element", element_name)
            return rule
        
        def set_fmt(rule, attr, value):
            for fmt in rule.findall("format"):
                if fmt.get("attr") == attr:
                    fmt.set("value", str(value))
                    return
            fmt = etree.SubElement(rule, "format")
            fmt.set("attr", attr)
            fmt.set("value", str(value))
        
        changes = []
        
        # Worksheet-level
        ws_rule = get_or_create_rule("worksheet")
        if params.background_color:
            set_fmt(ws_rule, "background-color", params.background_color)
            changes.append(f"Background → {params.background_color}")
        
        # Cell-level
        cell_rule = get_or_create_rule("cell")
        if params.font_name:
            set_fmt(cell_rule, "font-family", params.font_name)
            changes.append(f"Font → {params.font_name}")
        if params.font_size:
            set_fmt(cell_rule, "font-size", params.font_size)
            changes.append(f"Font size → {params.font_size}")
        if params.font_color:
            set_fmt(cell_rule, "font-color", params.font_color)
            changes.append(f"Font color → {params.font_color}")
        if params.border_color:
            set_fmt(cell_rule, "border-color", params.border_color)
            changes.append(f"Border color → {params.border_color}")
        if params.border_style:
            set_fmt(cell_rule, "border-style", params.border_style)
            changes.append(f"Border style → {params.border_style}")
        
        # Header
        header_rule = get_or_create_rule("header")
        if params.header_font_size:
            set_fmt(header_rule, "font-size", params.header_font_size)
            changes.append(f"Header font size → {params.header_font_size}")
        if params.header_font_color:
            set_fmt(header_rule, "font-color", params.header_font_color)
            changes.append(f"Header font color → {params.header_font_color}")
        
        # Mark styles
        mark_rule = get_or_create_rule("mark")
        if params.mark_transparency is not None:
            set_fmt(mark_rule, "mark-transparency", str(params.mark_transparency))
            changes.append(f"Mark transparency → {params.mark_transparency}")
        if params.mark_border_color:
            set_fmt(mark_rule, "stroke-color", params.mark_border_color)
            changes.append(f"Mark border → {params.mark_border_color}")
        
        # Row banding
        if params.row_band_color:
            band_rule = get_or_create_rule("table")
            set_fmt(band_rule, "band-color", params.row_band_color)
            set_fmt(band_rule, "band-size", "1")
            changes.append(f"Row band color → {params.row_band_color}")
        
        if not changes:
            return "No format changes specified."
        
        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Formatted worksheet **{params.worksheet_name}**\n\n"
            + "\n".join(f"- {c}" for c in changes) + "\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist this change."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #47: Add Dashboard Object (text, image, blank, web, filter)
# =============================================================================

class AddDashboardObjectInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    dashboard_name: str = Field(..., description="Name of the dashboard")
    object_type: str = Field(..., description="Object type: 'text', 'blank', 'image', 'web', 'title'")
    text_content: Optional[str] = Field(default=None, description="For 'text'/'title': the text content (supports <b>, <i> tags)")
    url: Optional[str] = Field(default=None, description="For 'web'/'image': the URL")
    x: int = Field(default=0, description="X position (Tableau units, 0-100000)")
    y: int = Field(default=0, description="Y position")
    w: int = Field(default=100000, description="Width")
    h: int = Field(default=10000, description="Height")
    background_color: Optional[str] = Field(default=None, description="Background color (hex)")
    font_size: Optional[str] = Field(default=None, description="Font size for text")
    font_color: Optional[str] = Field(default=None, description="Font color (hex) for text")

@mcp.tool(
    name="tableau_add_dashboard_object",
    description=(
        "Add a non-worksheet object to a dashboard: text box, title, blank spacer, "
        "image, or web page. Objects are positioned with x/y/w/h coordinates."
    )
)
async def tableau_add_dashboard_object(params: AddDashboardObjectInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        
        # Find dashboard
        db = None
        for d in root.findall(".//dashboard"):
            if d.get("name") == params.dashboard_name:
                db = d
                break
        if db is None:
            return f"Error: Dashboard '{params.dashboard_name}' not found."
        
        # Find the zones container
        zones = db.find(".//zones")
        if zones is None:
            zones = etree.SubElement(db, "zones")
        
        # Generate new zone ID
        existing_ids = [int(z.get("id", "0")) for z in zones.findall(".//zone") if z.get("id", "").isdigit()]
        new_id = str(max(existing_ids) + 1) if existing_ids else "100"
        
        obj_type = params.object_type.lower()
        
        # Create zone element
        zone = etree.SubElement(zones, "zone")
        zone.set("id", new_id)
        zone.set("x", str(params.x))
        zone.set("y", str(params.y))
        zone.set("w", str(params.w))
        zone.set("h", str(params.h))
        
        if obj_type == "text":
            zone.set("type", "text")
            zone.set("is-centered", "false")
            if params.text_content:
                ft = etree.SubElement(zone, "formatted-text")
                run = etree.SubElement(ft, "run")
                if params.font_size:
                    run.set("fontsize", params.font_size)
                if params.font_color:
                    run.set("fontcolor", params.font_color)
                run.text = params.text_content
        
        elif obj_type == "title":
            zone.set("type", "title")
            if params.text_content:
                ft = etree.SubElement(zone, "formatted-text")
                run = etree.SubElement(ft, "run")
                run.set("fontname", "Tableau Semibold")
                run.set("fontsize", params.font_size or "18")
                if params.font_color:
                    run.set("fontcolor", params.font_color)
                run.text = params.text_content
        
        elif obj_type == "blank":
            zone.set("type", "empty")
        
        elif obj_type == "image":
            zone.set("type", "bitmap")
            if params.url:
                zone.set("image", params.url)
        
        elif obj_type == "web":
            zone.set("type", "web")
            if params.url:
                zone.set("url", params.url)
        
        else:
            return f"Error: Unknown object type '{obj_type}'. Use: text, title, blank, image, web"
        
        if params.background_color:
            zone.set("background-color", params.background_color)
        
        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Added **{obj_type}** object to dashboard **{params.dashboard_name}**\n\n"
            f"**Zone ID:** {new_id}\n"
            f"**Position:** ({params.x}, {params.y}) {params.w}×{params.h}\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist this change."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #48: Modify Dashboard (resize, add/remove worksheet zones)
# =============================================================================

class ModifyDashboardInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    dashboard_name: str = Field(..., description="Name of the dashboard")
    new_width: Optional[int] = Field(default=None, description="New dashboard width in pixels")
    new_height: Optional[int] = Field(default=None, description="New dashboard height in pixels")
    add_worksheet: Optional[str] = Field(default=None, description="Worksheet name to add to the dashboard")
    add_ws_x: int = Field(default=0, description="X position for added worksheet")
    add_ws_y: int = Field(default=0, description="Y position for added worksheet")
    add_ws_w: int = Field(default=100000, description="Width for added worksheet")
    add_ws_h: int = Field(default=50000, description="Height for added worksheet")
    remove_zone_id: Optional[str] = Field(default=None, description="Zone ID to remove from dashboard")
    title: Optional[str] = Field(default=None, description="Set dashboard title text")

@mcp.tool(
    name="tableau_modify_dashboard",
    description=(
        "Modify an existing dashboard: resize, add/remove worksheet zones, "
        "set title. Use zone IDs from tableau_analyze_visuals."
    )
)
async def tableau_modify_dashboard(params: ModifyDashboardInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        
        db = None
        for d in root.findall(".//dashboard"):
            if d.get("name") == params.dashboard_name:
                db = d
                break
        if db is None:
            return f"Error: Dashboard '{params.dashboard_name}' not found."
        
        changes = []
        
        # Resize
        size = db.find("size")
        if params.new_width is not None:
            if size is None:
                size = etree.SubElement(db, "size")
            size.set("maxwidth", str(params.new_width))
            size.set("minwidth", str(params.new_width))
            changes.append(f"Width → {params.new_width}px")
        
        if params.new_height is not None:
            if size is None:
                size = etree.SubElement(db, "size")
            size.set("maxheight", str(params.new_height))
            size.set("minheight", str(params.new_height))
            changes.append(f"Height → {params.new_height}px")
        
        # Add worksheet
        if params.add_worksheet:
            # Verify worksheet exists
            ws_found = False
            for w in root.findall(".//worksheet"):
                if w.get("name") == params.add_worksheet:
                    ws_found = True
                    break
            if not ws_found:
                return f"Error: Worksheet '{params.add_worksheet}' not found."
            
            zones = db.find(".//zones")
            if zones is None:
                zones = etree.SubElement(db, "zones")
            
            existing_ids = [int(z.get("id", "0")) for z in zones.findall(".//zone") if z.get("id", "").isdigit()]
            new_id = str(max(existing_ids) + 1) if existing_ids else "100"
            
            zone = etree.SubElement(zones, "zone")
            zone.set("h", str(params.add_ws_h))
            zone.set("id", new_id)
            zone.set("name", params.add_worksheet)
            zone.set("w", str(params.add_ws_w))
            zone.set("x", str(params.add_ws_x))
            zone.set("y", str(params.add_ws_y))
            changes.append(f"Added worksheet '{params.add_worksheet}' (zone {new_id})")
        
        # Remove zone
        if params.remove_zone_id:
            removed = False
            for zone in db.findall(".//zone"):
                if zone.get("id") == params.remove_zone_id:
                    zone.getparent().remove(zone)
                    removed = True
                    changes.append(f"Removed zone {params.remove_zone_id}")
                    break
            if not removed:
                changes.append(f"⚠️ Zone ID '{params.remove_zone_id}' not found")
        
        # Title
        if params.title is not None:
            title_elem = db.find("title")
            if title_elem is None:
                title_elem = etree.SubElement(db, "title")
            # Clear existing
            for child in list(title_elem):
                title_elem.remove(child)
            ft = etree.SubElement(title_elem, "formatted-text")
            run = etree.SubElement(ft, "run")
            run.set("fontname", "Tableau Semibold")
            run.set("fontsize", "18")
            run.text = params.title
            changes.append(f"Title → '{params.title}'")
        
        if not changes:
            return "No changes specified."
        
        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Modified dashboard **{params.dashboard_name}**\n\n"
            + "\n".join(f"- {c}" for c in changes) + "\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist this change."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #49: Remove Reference Line
# =============================================================================

class RemoveReferenceLineInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name of the worksheet")
    refline_id: Optional[str] = Field(default=None, description="Reference line ID to remove (e.g., 'refline0'). If None, removes all.")

@mcp.tool(
    name="tableau_remove_reference_line",
    description="Remove a reference line from a worksheet by ID, or remove all reference lines."
)
async def tableau_remove_reference_line(params: RemoveReferenceLineInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        
        ws = None
        for w in root.findall(".//worksheet"):
            if w.get("name") == params.worksheet_name:
                ws = w
                break
        if ws is None:
            return f"Error: Worksheet '{params.worksheet_name}' not found."
        
        removed = 0
        for rl in ws.findall(".//reference-line"):
            if params.refline_id is None or rl.get("id") == params.refline_id:
                rl.getparent().remove(rl)
                removed += 1
        
        if removed == 0:
            return f"No reference lines found to remove."
        
        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Removed {removed} reference line(s) from **{params.worksheet_name}**\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist this change."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #50: Remove Worksheet Filter
# =============================================================================

class RemoveWorksheetFilterInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name of the worksheet")
    field_name: Optional[str] = Field(default=None, description="Field name of filter to remove. If None, removes all filters.")

@mcp.tool(
    name="tableau_remove_worksheet_filter",
    description="Remove a filter from a worksheet. Specify field_name to remove specific filter, or omit to remove all."
)
async def tableau_remove_worksheet_filter(params: RemoveWorksheetFilterInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        
        ws = None
        for w in root.findall(".//worksheet"):
            if w.get("name") == params.worksheet_name:
                ws = w
                break
        if ws is None:
            return f"Error: Worksheet '{params.worksheet_name}' not found."
        
        removed = 0
        for filt in ws.findall(".//filter"):
            if params.field_name:
                col = filt.get("column", "")
                if params.field_name in col or params.field_name.lower() in col.lower():
                    filt.getparent().remove(filt)
                    removed += 1
            else:
                filt.getparent().remove(filt)
                removed += 1
        
        if removed == 0:
            return f"No matching filters found."
        
        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Removed {removed} filter(s) from **{params.worksheet_name}**\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist this change."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #51: Remove Dashboard
# =============================================================================

class RemoveDashboardInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    dashboard_name: str = Field(..., description="Name of the dashboard to remove")

@mcp.tool(
    name="tableau_remove_dashboard",
    description="Remove a dashboard from the workbook, including its window entry and device layouts."
)
async def tableau_remove_dashboard(params: RemoveDashboardInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        
        # Remove dashboard element
        dashboards = root.find("dashboards")
        if dashboards is None:
            return "Error: No dashboards section in workbook."
        
        removed = False
        for db in dashboards.findall("dashboard"):
            if db.get("name") == params.dashboard_name:
                dashboards.remove(db)
                removed = True
                break
        
        if not removed:
            return f"Error: Dashboard '{params.dashboard_name}' not found."
        
        # Remove window entry
        windows = root.find("windows")
        if windows is not None:
            for win in windows.findall("window"):
                if win.get("name") == params.dashboard_name:
                    windows.remove(win)
                    break
        
        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Removed dashboard **{params.dashboard_name}**\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist this change."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #52: Rename Dashboard
# =============================================================================

class RenameDashboardInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    old_name: str = Field(..., description="Current dashboard name")
    new_name: str = Field(..., description="New dashboard name")

@mcp.tool(
    name="tableau_rename_dashboard",
    description="Rename a dashboard and update all references (windows, actions)."
)
async def tableau_rename_dashboard(params: RenameDashboardInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()
        
        updated = 0
        
        # Rename dashboard element
        for db in root.findall(".//dashboard"):
            if db.get("name") == params.old_name:
                db.set("name", params.new_name)
                updated += 1
                break
        
        if updated == 0:
            return f"Error: Dashboard '{params.old_name}' not found."
        
        # Update window reference
        for win in root.findall(".//window"):
            if win.get("name") == params.old_name:
                win.set("name", params.new_name)
                updated += 1
        
        # Update actions that reference this dashboard
        for action in root.findall(".//action"):
            for src in action.findall(".//source"):
                if src.get("dashboard") == params.old_name:
                    src.set("dashboard", params.new_name)
                    updated += 1
            for cmd in action.findall(".//command"):
                for p in cmd.findall("param"):
                    if p.get("name") == "target" and p.get("value") == params.old_name:
                        p.set("value", params.new_name)
                        updated += 1
        
        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Renamed dashboard **{params.old_name}** → **{params.new_name}**\n\n"
            f"**Updated {updated} references.**\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist this change."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #53: Remove Sort
# =============================================================================

class RemoveSortInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name of the worksheet")
    field_name: Optional[str] = Field(default=None, description="Field name to remove sort from. If None, removes all sorts.")

@mcp.tool(
    name="tableau_remove_sort",
    description="Remove a sort from a worksheet. Specify field_name for a specific sort, or omit to remove all sorts."
)
async def tableau_remove_sort(params: RemoveSortInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        ws = None
        for w in root.findall(".//worksheet"):
            if w.get("name") == params.worksheet_name:
                ws = w
                break
        if ws is None:
            return f"Error: Worksheet '{params.worksheet_name}' not found."

        removed = 0
        for sort_el in ws.findall(".//sort"):
            if params.field_name:
                col = sort_el.get("column", "")
                if params.field_name in col or params.field_name.lower() in col.lower():
                    sort_el.getparent().remove(sort_el)
                    removed += 1
            else:
                sort_el.getparent().remove(sort_el)
                removed += 1

        if removed == 0:
            return "No matching sorts found."

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Removed {removed} sort(s) from **{params.worksheet_name}**\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #54: Remove Datasource Filter
# =============================================================================

class RemoveDatasourceFilterInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    field_name: Optional[str] = Field(default=None, description="Field name to remove filter for. None = remove all.")
    datasource_name: Optional[str] = Field(default=None, description="Datasource name (auto if only one)")

@mcp.tool(
    name="tableau_remove_datasource_filter",
    description="Remove a datasource-level filter. Specify field_name for a specific filter, or omit to remove all."
)
async def tableau_remove_datasource_filter(params: RemoveDatasourceFilterInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        removed = 0
        for ds in root.findall(".//datasource"):
            ds_caption = ds.get("caption", "")
            ds_name_attr = ds.get("name", "")
            if ds_name_attr == "Parameters":
                continue
            if params.datasource_name and params.datasource_name not in (ds_caption, ds_name_attr):
                continue
            for filt in ds.findall("filter"):
                if params.field_name:
                    col = filt.get("column", "")
                    if params.field_name in col:
                        ds.remove(filt)
                        removed += 1
                else:
                    ds.remove(filt)
                    removed += 1

        if removed == 0:
            return "No matching datasource filters found."

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Removed {removed} datasource filter(s)\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #55: Set Worksheet Title
# =============================================================================

class SetWorksheetTitleInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name of the worksheet")
    title_text: str = Field(..., description="Title text. Use <field> placeholders for dynamic fields (e.g., '<Sheet Name>').")
    font_name: Optional[str] = Field(default=None, description="Font name (e.g., 'Tableau Semibold')")
    font_size: Optional[str] = Field(default=None, description="Font size (e.g., '15')")
    font_color: Optional[str] = Field(default=None, description="Font color hex (e.g., '#333333')")
    hide_title: Optional[bool] = Field(default=None, description="Set True to hide the title entirely")

@mcp.tool(
    name="tableau_set_worksheet_title",
    description="Set or hide a worksheet title with formatted text, font, size, and color."
)
async def tableau_set_worksheet_title(params: SetWorksheetTitleInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        ws = None
        for w in root.findall(".//worksheet"):
            if w.get("name") == params.worksheet_name:
                ws = w
                break
        if ws is None:
            return f"Error: Worksheet '{params.worksheet_name}' not found."

        table = ws.find(".//table")
        if table is None:
            return "Error: No table element."

        view = table.find("view")
        if view is None:
            view = etree.SubElement(table, "view")

        if params.hide_title:
            # Set title to hidden
            title_el = ws.find("title")
            if title_el is not None:
                ws.remove(title_el)
            # Use style-rule to hide
            style = ws.find("style")
            if style is None:
                style = etree.SubElement(ws, "style")
            for rule in style.findall("style-rule"):
                if rule.get("element") == "title":
                    style.remove(rule)
            rule = etree.SubElement(style, "style-rule")
            rule.set("element", "title")
            fmt = etree.SubElement(rule, "format")
            fmt.set("attr", "display")
            fmt.set("value", "false")
            _workbook_cache[os.path.expanduser(params.filepath)] = tree
            return (
                f"✅ Hidden title on **{params.worksheet_name}**\n\n"
                f"**Important:** Call `tableau_save_workbook` to persist."
            )

        # Set title
        title_el = ws.find("title")
        if title_el is None:
            title_el = etree.SubElement(ws, "title")
        # Clear existing content
        for child in list(title_el):
            title_el.remove(child)

        ft = etree.SubElement(title_el, "formatted-text")
        run = etree.SubElement(ft, "run")
        if params.font_name:
            run.set("fontname", params.font_name)
        if params.font_size:
            run.set("fontsize", params.font_size)
        if params.font_color:
            run.set("fontcolor", params.font_color)
        run.text = params.title_text

        # Make sure title is visible
        style = ws.find("style")
        if style is not None:
            for rule in style.findall("style-rule"):
                if rule.get("element") == "title":
                    for fmt in rule.findall("format"):
                        if fmt.get("attr") == "display" and fmt.get("value") == "false":
                            rule.remove(fmt)

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Set title on **{params.worksheet_name}**: \"{params.title_text}\"\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #56: Hide/Unhide Field
# =============================================================================

class HideFieldInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    field_name: str = Field(..., description="Field name to hide/unhide")
    hidden: bool = Field(default=True, description="True to hide, False to unhide")
    datasource_name: Optional[str] = Field(default=None, description="Datasource name (auto if only one)")

@mcp.tool(
    name="tableau_hide_field",
    description="Hide or unhide a field in the data pane. Hidden fields don't appear in the field list but remain usable."
)
async def tableau_hide_field(params: HideFieldInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        target_ds = None
        for ds in root.findall(".//datasource"):
            ds_name = ds.get("name", "")
            ds_caption = ds.get("caption", "")
            if ds_name == "Parameters":
                continue
            if params.datasource_name and params.datasource_name not in (ds_caption, ds_name):
                continue
            target_ds = ds
            break

        if target_ds is None:
            return "Error: Datasource not found."

        col = _find_column_in_ds(target_ds, params.field_name)
        if col is None:
            return f"Error: Field '{params.field_name}' not found."

        if params.hidden:
            col.set("hidden", "true")
        else:
            if "hidden" in col.attrib:
                del col.attrib["hidden"]

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        action = "Hidden" if params.hidden else "Unhidden"
        return (
            f"✅ {action} field **{params.field_name}**\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #57: Add Table Calculation
# =============================================================================

class AddTableCalculationInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    field_name: str = Field(..., description="Name for the table calculation field (e.g., 'Running Total Sales')")
    formula: str = Field(..., description="Tableau formula: e.g., 'RUNNING_SUM(SUM([Sales]))', 'WINDOW_AVG(SUM([Profit]))', 'TOTAL(SUM([Sales]))'")
    datasource_name: Optional[str] = Field(default=None, description="Datasource (auto if only one)")
    addressing: Optional[str] = Field(default=None, description="Table calc addressing: comma-separated field names for 'compute using' (e.g., 'Category,Region')")

@mcp.tool(
    name="tableau_add_table_calculation",
    description=(
        "Add a table calculation field (running totals, window averages, "
        "percent of total, rank, moving average, etc.). "
        "Common functions: RUNNING_SUM, RUNNING_AVG, WINDOW_SUM, WINDOW_AVG, "
        "TOTAL, RANK, INDEX, FIRST, LAST, LOOKUP, SIZE, PREVIOUS_VALUE."
    )
)
async def tableau_add_table_calculation(params: AddTableCalculationInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        # Find datasource
        target_ds = None
        for ds in root.findall(".//datasource"):
            ds_name = ds.get("name", "")
            ds_caption = ds.get("caption", "")
            if ds_name == "Parameters":
                continue
            if params.datasource_name and params.datasource_name not in (ds_caption, ds_name):
                continue
            target_ds = ds
            if not params.datasource_name:
                break

        if target_ds is None:
            return "Error: Datasource not found."

        # Check for duplicate
        for col in target_ds.findall("column"):
            if col.get("caption") == params.field_name:
                return f"Error: Field '{params.field_name}' already exists."

        # Create the table calculation column
        safe_name = "Calculation_TC_" + params.field_name.replace(" ", "_").replace("/", "_")
        col = etree.SubElement(target_ds, "column")
        col.set("caption", params.field_name)
        col.set("datatype", "real")
        col.set("name", f"[{safe_name}]")
        col.set("role", "measure")
        col.set("type", "quantitative")

        calc = etree.SubElement(col, "calculation")
        calc.set("class", "tableau")
        calc.set("formula", params.formula)

        # Table calc addressing
        if params.addressing:
            fields = [f.strip() for f in params.addressing.split(",")]
            for field in fields:
                addr = etree.SubElement(calc, "table-calc-field")
                addr.set("field", field)

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Created table calculation **{params.field_name}**\n\n"
            f"**Formula:** `{params.formula}`\n"
            + (f"**Addressing:** {params.addressing}\n" if params.addressing else "")
            + f"\n**Important:** Call `tableau_save_workbook` to persist."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #58: Set Field Description
# =============================================================================

class SetFieldDescriptionInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    field_name: str = Field(..., description="Field name to add description to")
    description: str = Field(..., description="Description text for the field")
    datasource_name: Optional[str] = Field(default=None, description="Datasource (auto if only one)")

@mcp.tool(
    name="tableau_set_field_description",
    description="Set or update the description/comment on a field. Descriptions appear as tooltips in the data pane."
)
async def tableau_set_field_description(params: SetFieldDescriptionInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        target_ds = None
        for ds in root.findall(".//datasource"):
            ds_name = ds.get("name", "")
            ds_caption = ds.get("caption", "")
            if ds_name == "Parameters":
                continue
            if params.datasource_name and params.datasource_name not in (ds_caption, ds_name):
                continue
            target_ds = ds
            break

        if target_ds is None:
            return "Error: Datasource not found."

        col = _find_column_in_ds(target_ds, params.field_name)
        if col is None:
            return f"Error: Field '{params.field_name}' not found."

        # Find or create desc element
        desc = col.find("desc")
        if desc is None:
            desc = etree.SubElement(col, "desc")
        # Clear existing
        for child in list(desc):
            desc.remove(child)

        ft = etree.SubElement(desc, "formatted-text")
        run = etree.SubElement(ft, "run")
        run.text = params.description

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Set description on **{params.field_name}**: \"{params.description}\"\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #59: Set Default Aggregation
# =============================================================================

class SetDefaultAggregationInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    field_name: str = Field(..., description="Field name")
    aggregation: str = Field(..., description="Default aggregation: 'sum', 'avg', 'min', 'max', 'count', 'countd', 'median', 'attr', 'none'")
    datasource_name: Optional[str] = Field(default=None, description="Datasource (auto if only one)")

@mcp.tool(
    name="tableau_set_default_aggregation",
    description="Set the default aggregation for a measure field (sum, avg, min, max, count, countd, median, attr, none)."
)
async def tableau_set_default_aggregation(params: SetDefaultAggregationInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        target_ds = None
        for ds in root.findall(".//datasource"):
            ds_name = ds.get("name", "")
            ds_caption = ds.get("caption", "")
            if ds_name == "Parameters":
                continue
            if params.datasource_name and params.datasource_name not in (ds_caption, ds_name):
                continue
            target_ds = ds
            break

        if target_ds is None:
            return "Error: Datasource not found."

        col = _find_column_in_ds(target_ds, params.field_name)
        if col is None:
            return f"Error: Field '{params.field_name}' not found."

        agg_map = {
            "sum": "Sum", "avg": "Avg", "min": "Min", "max": "Max",
            "count": "Count", "countd": "CountD", "median": "Median",
            "attr": "Attr", "none": "None"
        }
        agg_val = agg_map.get(params.aggregation.lower())
        if not agg_val:
            return f"Error: Invalid aggregation. Use: {', '.join(agg_map.keys())}"

        col.set("aggregation", agg_val)

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Set default aggregation on **{params.field_name}** → **{agg_val}**\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #60: Convert Field Role (Dimension ↔ Measure)
# =============================================================================

class ConvertFieldRoleInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    field_name: str = Field(..., description="Field name to convert")
    new_role: str = Field(..., description="New role: 'dimension' or 'measure'")
    datasource_name: Optional[str] = Field(default=None, description="Datasource (auto if only one)")

@mcp.tool(
    name="tableau_convert_field_role",
    description="Convert a field between dimension and measure roles. Equivalent to dragging a field between Dimensions and Measures in Tableau."
)
async def tableau_convert_field_role(params: ConvertFieldRoleInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        target_ds = None
        for ds in root.findall(".//datasource"):
            ds_name = ds.get("name", "")
            ds_caption = ds.get("caption", "")
            if ds_name == "Parameters":
                continue
            if params.datasource_name and params.datasource_name not in (ds_caption, ds_name):
                continue
            target_ds = ds
            break

        if target_ds is None:
            return "Error: Datasource not found."

        col = _find_column_in_ds(target_ds, params.field_name)
        if col is None:
            return f"Error: Field '{params.field_name}' not found."

        new_role = params.new_role.lower()
        if new_role not in ("dimension", "measure"):
            return "Error: new_role must be 'dimension' or 'measure'."

        old_role = col.get("role", "dimension")
        col.set("role", new_role)

        if new_role == "measure":
            col.set("type", "quantitative")
        else:
            col.set("type", "nominal")

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Converted **{params.field_name}**: {old_role} → **{new_role}**\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #61: Set Geographic Role
# =============================================================================

class SetGeoRoleInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    field_name: str = Field(..., description="Field name to set geographic role on")
    geo_role: str = Field(..., description="Geographic role: 'Country', 'State', 'City', 'ZipCode', 'County', 'CBSA', 'AreaCode', 'Latitude', 'Longitude', 'none'")
    datasource_name: Optional[str] = Field(default=None, description="Datasource (auto if only one)")

@mcp.tool(
    name="tableau_set_geo_role",
    description=(
        "Set the geographic role of a field for map visualizations. "
        "Roles: Country, State, City, ZipCode, County, CBSA, AreaCode, Latitude, Longitude, or 'none' to remove."
    )
)
async def tableau_set_geo_role(params: SetGeoRoleInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        target_ds = None
        for ds in root.findall(".//datasource"):
            ds_name = ds.get("name", "")
            ds_caption = ds.get("caption", "")
            if ds_name == "Parameters":
                continue
            if params.datasource_name and params.datasource_name not in (ds_caption, ds_name):
                continue
            target_ds = ds
            break

        if target_ds is None:
            return "Error: Datasource not found."

        col = _find_column_in_ds(target_ds, params.field_name)
        if col is None:
            return f"Error: Field '{params.field_name}' not found."

        geo_map = {
            "country": "[Country].[Name]",
            "state": "[State].[Name]",
            "city": "[City].[Name]",
            "zipcode": "[ZipCode].[Name]",
            "county": "[County].[Name]",
            "cbsa": "[CBSA/MSA].[Name]",
            "areacode": "[AreaCode].[Name]",
            "latitude": "[Geographical].[Latitude]",
            "longitude": "[Geographical].[Longitude]",
        }

        role_key = params.geo_role.lower()
        if role_key == "none":
            if "semantic-role" in col.attrib:
                del col.attrib["semantic-role"]
            _workbook_cache[os.path.expanduser(params.filepath)] = tree
            return (
                f"✅ Removed geographic role from **{params.field_name}**\n\n"
                f"**Important:** Call `tableau_save_workbook` to persist."
            )

        sem_role = geo_map.get(role_key)
        if not sem_role:
            return f"Error: Unknown geo role '{params.geo_role}'. Use: {', '.join(geo_map.keys())}"

        col.set("semantic-role", sem_role)

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Set geographic role on **{params.field_name}** → **{params.geo_role}**\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #62: Reorder Shelves (modify rows/columns field order)
# =============================================================================

class ReorderShelvesInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name of the worksheet")
    rows: Optional[List[str]] = Field(default=None, description="New ordered list of fields for Rows shelf (e.g., ['Category', 'Sub-Category'])")
    cols: Optional[List[str]] = Field(default=None, description="New ordered list of fields for Columns shelf (e.g., ['YEAR(Order Date)', 'SUM(Sales)'])")

@mcp.tool(
    name="tableau_reorder_shelves",
    description=(
        "Reorder fields on the Rows and Columns shelves. Provide a new ordered list of field names. "
        "Fields are auto-resolved to their qualified Tableau references."
    )
)
async def tableau_reorder_shelves(params: ReorderShelvesInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        ws = None
        for w in root.findall(".//worksheet"):
            if w.get("name") == params.worksheet_name:
                ws = w
                break
        if ws is None:
            return f"Error: Worksheet '{params.worksheet_name}' not found."

        table = ws.find(".//table")
        if table is None:
            return "Error: No table element."

        ds, ds_name = _find_ws_datasource(root, ws)
        changes = []

        def resolve_field_ref(field_str):
            """Resolve a human-friendly field name to Tableau qualified ref."""
            # If already qualified, use as-is
            if field_str.startswith("["):
                return field_str
            # Try to find column
            col = _find_column_in_ds(ds, field_str)
            if col:
                col_name = col.get("name", "").strip("[]")
                role = col.get("role", "dimension")
                if role == "measure":
                    return f"[{ds_name}].[sum:{col_name}:qk]"
                else:
                    return f"[{ds_name}].[none:{col_name}:nk]"
            # Return as-is, wrapped
            return field_str

        if params.rows is not None:
            rows_el = table.find("rows")
            if rows_el is None:
                rows_el = etree.SubElement(table, "rows")
            refs = [resolve_field_ref(f) for f in params.rows]
            rows_el.text = " ".join(refs) if refs else None
            changes.append(f"Rows → {' / '.join(params.rows)}")

        if params.cols is not None:
            cols_el = table.find("cols")
            if cols_el is None:
                cols_el = etree.SubElement(table, "cols")
            refs = [resolve_field_ref(f) for f in params.cols]
            cols_el.text = " ".join(refs) if refs else None
            changes.append(f"Cols → {' / '.join(params.cols)}")

        if not changes:
            return "No changes specified. Provide rows or cols."

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Reordered shelves on **{params.worksheet_name}**\n\n"
            + "\n".join(f"- {c}" for c in changes) + "\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #63: Set Dashboard Layout (position/size zones)
# =============================================================================

class SetDashboardLayoutInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    dashboard_name: str = Field(..., description="Name of the dashboard")
    zone_id: Optional[str] = Field(default=None, description="Zone ID to reposition/resize. Get from tableau_analyze_visuals.")
    zone_name: Optional[str] = Field(default=None, description="Or: worksheet/object name to find the zone")
    x: Optional[int] = Field(default=None, description="New X position")
    y: Optional[int] = Field(default=None, description="New Y position")
    w: Optional[int] = Field(default=None, description="New width")
    h: Optional[int] = Field(default=None, description="New height")

@mcp.tool(
    name="tableau_set_dashboard_layout",
    description="Reposition or resize a zone in a dashboard. Specify zone by ID or worksheet name."
)
async def tableau_set_dashboard_layout(params: SetDashboardLayoutInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        db = None
        for d in root.findall(".//dashboard"):
            if d.get("name") == params.dashboard_name:
                db = d
                break
        if db is None:
            return f"Error: Dashboard '{params.dashboard_name}' not found."

        # Find the target zone
        target_zone = None
        for zone in db.findall(".//zone"):
            if params.zone_id and zone.get("id") == params.zone_id:
                target_zone = zone
                break
            if params.zone_name and zone.get("name") == params.zone_name:
                target_zone = zone
                break

        if target_zone is None:
            identifier = params.zone_id or params.zone_name
            avail = [(z.get("id","?"), z.get("name","")) for z in db.findall(".//zone")]
            avail_str = ", ".join(f"id={a[0]} name={a[1]}" for a in avail[:15])
            return f"Error: Zone '{identifier}' not found.\nAvailable: {avail_str}"

        changes = []
        if params.x is not None:
            target_zone.set("x", str(params.x))
            changes.append(f"X → {params.x}")
        if params.y is not None:
            target_zone.set("y", str(params.y))
            changes.append(f"Y → {params.y}")
        if params.w is not None:
            target_zone.set("w", str(params.w))
            changes.append(f"W → {params.w}")
        if params.h is not None:
            target_zone.set("h", str(params.h))
            changes.append(f"H → {params.h}")

        if not changes:
            return "No layout changes specified."

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        zone_label = params.zone_id or params.zone_name
        return (
            f"✅ Updated layout for zone **{zone_label}** in **{params.dashboard_name}**\n\n"
            + "\n".join(f"- {c}" for c in changes) + "\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #64: Add Quick Filter to Dashboard
# =============================================================================

class AddDashboardFilterInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    dashboard_name: str = Field(..., description="Name of the dashboard")
    worksheet_name: str = Field(..., description="Worksheet that contains the filter")
    field_name: str = Field(..., description="Field name to show as quick filter (e.g., 'Region', 'Category')")
    x: int = Field(default=0, description="X position for the filter card")
    y: int = Field(default=0, description="Y position")
    w: int = Field(default=20000, description="Width")
    h: int = Field(default=50000, description="Height")

@mcp.tool(
    name="tableau_add_dashboard_filter",
    description="Add a quick filter card to a dashboard, exposing a worksheet filter as an interactive control."
)
async def tableau_add_dashboard_filter(params: AddDashboardFilterInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        db = None
        for d in root.findall(".//dashboard"):
            if d.get("name") == params.dashboard_name:
                db = d
                break
        if db is None:
            return f"Error: Dashboard '{params.dashboard_name}' not found."

        # Verify worksheet exists
        ws_found = False
        for w in root.findall(".//worksheet"):
            if w.get("name") == params.worksheet_name:
                ws_found = True
                break
        if not ws_found:
            return f"Error: Worksheet '{params.worksheet_name}' not found."

        # Resolve field reference
        ws = None
        for w in root.findall(".//worksheet"):
            if w.get("name") == params.worksheet_name:
                ws = w
                break
        ds, ds_name = _find_ws_datasource(root, ws)
        col = _find_column_in_ds(ds, params.field_name)
        if col is None:
            return f"Error: Field '{params.field_name}' not found."
        col_name = col.get("name", "").strip("[]")
        qualified = f"[{ds_name}].[none:{col_name}:nk]"

        # Add filter zone to dashboard
        zones = db.find(".//zones")
        if zones is None:
            zones = etree.SubElement(db, "zones")

        existing_ids = [int(z.get("id", "0")) for z in zones.findall(".//zone") if z.get("id", "").isdigit()]
        new_id = str(max(existing_ids) + 1) if existing_ids else "100"

        zone = etree.SubElement(zones, "zone")
        zone.set("h", str(params.h))
        zone.set("id", new_id)
        zone.set("name", params.worksheet_name)
        zone.set("type-v2", "filter")
        zone.set("w", str(params.w))
        zone.set("x", str(params.x))
        zone.set("y", str(params.y))
        zone.set("param", qualified)

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Added quick filter **{params.field_name}** to dashboard **{params.dashboard_name}**\n\n"
            f"**Source:** {params.worksheet_name}\n"
            f"**Zone ID:** {new_id}\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #65: Set Data Source Name/Caption
# =============================================================================

class SetDatasourceCaptionInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    datasource_name: str = Field(..., description="Current datasource name or caption")
    new_caption: str = Field(..., description="New display name for the datasource")

@mcp.tool(
    name="tableau_set_datasource_caption",
    description="Set or update the display name (caption) of a datasource."
)
async def tableau_set_datasource_caption(params: SetDatasourceCaptionInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        for ds in root.findall(".//datasource"):
            ds_name = ds.get("name", "")
            ds_caption = ds.get("caption", "")
            if ds_name == "Parameters":
                continue
            if params.datasource_name in (ds_caption, ds_name):
                old = ds_caption or ds_name
                ds.set("caption", params.new_caption)
                _workbook_cache[os.path.expanduser(params.filepath)] = tree
                return (
                    f"✅ Renamed datasource **{old}** → **{params.new_caption}**\n\n"
                    f"**Important:** Call `tableau_save_workbook` to persist."
                )

        return f"Error: Datasource '{params.datasource_name}' not found."
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #66: Set Mark Type
# =============================================================================

class SetMarkTypeInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name of the worksheet")
    mark_type: str = Field(..., description="Mark type: 'Automatic', 'Bar', 'Line', 'Area', 'Circle', 'Square', 'Shape', 'Pie', 'Gantt Bar', 'Text', 'Map', 'Polygon', 'Density'")

@mcp.tool(
    name="tableau_set_mark_type",
    description="Change the mark type of a worksheet (Bar, Line, Area, Circle, Square, Shape, Pie, Gantt Bar, Text, Map, Polygon, Density, Automatic)."
)
async def tableau_set_mark_type(params: SetMarkTypeInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        ws = None
        for w in root.findall(".//worksheet"):
            if w.get("name") == params.worksheet_name:
                ws = w
                break
        if ws is None:
            return f"Error: Worksheet '{params.worksheet_name}' not found."

        table = ws.find(".//table")
        if table is None:
            return "Error: No table element."

        valid_types = {
            "automatic": "Automatic", "bar": "Bar", "line": "Line",
            "area": "Area", "circle": "Circle", "square": "Square",
            "shape": "Shape", "pie": "Pie", "gantt bar": "Gantt Bar",
            "text": "Text", "map": "Map", "polygon": "Polygon",
            "density": "Density"
        }
        mt = valid_types.get(params.mark_type.lower())
        if not mt:
            return f"Error: Invalid mark type. Use: {', '.join(valid_types.values())}"

        # Find or create pane > mark
        for pane in table.findall(".//pane"):
            mark_el = pane.find("mark")
            if mark_el is None:
                mark_el = etree.SubElement(pane, "mark")
            mark_el.set("class", mt)

        # If no panes, create one
        panes = table.findall(".//pane")
        if not panes:
            view = table.find("view")
            if view is None:
                view = etree.SubElement(table, "view")
            panes_el = view.find("panes")
            if panes_el is None:
                panes_el = etree.SubElement(view, "panes")
            pane = etree.SubElement(panes_el, "pane")
            mark_el = etree.SubElement(pane, "mark")
            mark_el.set("class", mt)

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Set mark type on **{params.worksheet_name}** → **{mt}**\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #67: Add Relative Date Filter
# =============================================================================

class AddRelativeDateFilterInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name of the worksheet")
    field_name: str = Field(..., description="Date field name (e.g., 'Order Date')")
    period_type: str = Field(..., description="Period: 'years', 'quarters', 'months', 'weeks', 'days'")
    range_type: str = Field(..., description="Range: 'last' (last N), 'next' (next N), 'current', 'todate' (year/quarter/month to date), 'lastn', 'nextn'")
    range_n: Optional[int] = Field(default=None, description="Number of periods for 'lastn'/'nextn' (e.g., 3 for last 3 months)")
    include_null: bool = Field(default=False, description="Include null dates")
    datasource_name: Optional[str] = Field(default=None, description="Datasource (auto if only one)")

@mcp.tool(
    name="tableau_add_relative_date_filter",
    description=(
        "Add a relative date filter (Last N months, YTD, current quarter, etc.). "
        "Supports: last/next/current/todate/lastn/nextn with years/quarters/months/weeks/days."
    )
)
async def tableau_add_relative_date_filter(params: AddRelativeDateFilterInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        ws = None
        for w in root.findall(".//worksheet"):
            if w.get("name") == params.worksheet_name:
                ws = w
                break
        if ws is None:
            return f"Error: Worksheet '{params.worksheet_name}' not found."

        ds, ds_name = _find_ws_datasource(root, ws)
        if ds is None:
            return "Error: Cannot determine datasource."

        col = _find_column_in_ds(ds, params.field_name)
        if col is None:
            return f"Error: Field '{params.field_name}' not found."

        col_name = col.get("name", "").strip("[]")
        qualified = f"[{ds_name}].[none:{col_name}:nk]"

        period_map = {
            "years": "years", "quarters": "quarters", "months": "months",
            "weeks": "weeks", "days": "days"
        }
        period = period_map.get(params.period_type.lower())
        if not period:
            return f"Error: Invalid period. Use: {', '.join(period_map.keys())}"

        table = ws.find(".//table")
        if table is None:
            return "Error: No table element."

        view = table.find("view")
        if view is None:
            view = etree.SubElement(table, "view")

        # Create filter element
        filt = etree.SubElement(view, "filter")
        filt.set("class", "relative-date")
        filt.set("column", qualified)
        filt.set("first-period", params.range_type.lower())
        filt.set("include-future", "true")
        filt.set("include-null", str(params.include_null).lower())
        filt.set("last-period", params.range_type.lower())
        filt.set("period-type", period)

        if params.range_n and params.range_type.lower() in ("lastn", "nextn", "last", "next"):
            filt.set("range-n", str(params.range_n))
            filt.set("range-type", "lastn" if "last" in params.range_type.lower() else "nextn")
        elif params.range_type.lower() == "current":
            filt.set("range-type", "current")
        elif params.range_type.lower() == "todate":
            filt.set("range-type", "todate")

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        desc = f"{params.range_type}"
        if params.range_n:
            desc = f"last {params.range_n} {params.period_type}"
        return (
            f"✅ Added relative date filter on **{params.field_name}**: **{desc}**\n\n"
            f"**Worksheet:** {params.worksheet_name}\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #68: Add Annotation
# =============================================================================

class AddAnnotationInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name of the worksheet")
    text: str = Field(..., description="Annotation text. Use <field> for dynamic refs.")
    annotation_type: str = Field(default="area", description="Type: 'point', 'mark', 'area'")
    x: Optional[float] = Field(default=None, description="X position (0.0-1.0 normalized)")
    y: Optional[float] = Field(default=None, description="Y position (0.0-1.0 normalized)")
    font_size: Optional[str] = Field(default=None, description="Font size (e.g., '10')")
    font_color: Optional[str] = Field(default=None, description="Font color hex")

@mcp.tool(
    name="tableau_add_annotation",
    description="Add a text annotation (point, mark, or area) to a worksheet."
)
async def tableau_add_annotation(params: AddAnnotationInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        ws = None
        for w in root.findall(".//worksheet"):
            if w.get("name") == params.worksheet_name:
                ws = w
                break
        if ws is None:
            return f"Error: Worksheet '{params.worksheet_name}' not found."

        table = ws.find(".//table")
        if table is None:
            return "Error: No table element."

        view = table.find("view")
        if view is None:
            view = etree.SubElement(table, "view")

        annotations = view.find("annotations")
        if annotations is None:
            annotations = etree.SubElement(view, "annotations")

        anno = etree.SubElement(annotations, "annotation")
        anno.set("class", params.annotation_type)

        ft = etree.SubElement(anno, "formatted-text")
        run = etree.SubElement(ft, "run")
        if params.font_size:
            run.set("fontsize", params.font_size)
        if params.font_color:
            run.set("fontcolor", params.font_color)
        run.text = params.text

        if params.x is not None:
            anno.set("x", str(params.x))
        if params.y is not None:
            anno.set("y", str(params.y))

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Added **{params.annotation_type}** annotation on **{params.worksheet_name}**: \"{params.text}\"\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #69: Swap Rows and Columns
# =============================================================================

class SwapRowsColsInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name of the worksheet")

@mcp.tool(
    name="tableau_swap_rows_cols",
    description="Swap the Rows and Columns shelves on a worksheet (transpose the view)."
)
async def tableau_swap_rows_cols(params: SwapRowsColsInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        ws = None
        for w in root.findall(".//worksheet"):
            if w.get("name") == params.worksheet_name:
                ws = w
                break
        if ws is None:
            return f"Error: Worksheet '{params.worksheet_name}' not found."

        table = ws.find(".//table")
        if table is None:
            return "Error: No table element."

        rows_el = table.find("rows")
        cols_el = table.find("cols")

        rows_text = rows_el.text if rows_el is not None else None
        cols_text = cols_el.text if cols_el is not None else None

        if rows_el is None:
            rows_el = etree.SubElement(table, "rows")
        if cols_el is None:
            cols_el = etree.SubElement(table, "cols")

        rows_el.text = cols_text
        cols_el.text = rows_text

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Swapped Rows ↔ Columns on **{params.worksheet_name}**\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #70: List Worksheets
# =============================================================================

class ListWorksheetsInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)

@mcp.tool(
    name="tableau_list_worksheets",
    description="List all worksheets in a workbook with basic info (name, mark type, datasource)."
)
async def tableau_list_worksheets(params: ListWorksheetsInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        worksheets = root.findall(".//worksheet")
        if not worksheets:
            return "No worksheets found."

        lines = [f"**Worksheets ({len(worksheets)}):**\n"]
        for ws in worksheets:
            name = ws.get("name", "?")
            mark = "?"
            for pane in ws.findall(".//pane"):
                mark_el = pane.find("mark")
                if mark_el is not None:
                    mark = mark_el.get("class", "Automatic")
                    break
            ds_deps = ws.findall(".//datasource-dependencies")
            ds_name = ds_deps[0].get("datasource", "?") if ds_deps else "?"
            lines.append(f"- **{name}** (mark: {mark}, ds: {ds_name})")

        return "\n".join(lines)
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #71: List Dashboards
# =============================================================================

class ListDashboardsInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)

@mcp.tool(
    name="tableau_list_dashboards",
    description="List all dashboards in a workbook with size and zone info."
)
async def tableau_list_dashboards(params: ListDashboardsInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        dashboards = root.findall(".//dashboard")
        if not dashboards:
            return "No dashboards found."

        lines = [f"**Dashboards ({len(dashboards)}):**\n"]
        for db in dashboards:
            name = db.get("name", "?")
            size = db.find("size")
            w = size.get("maxwidth", "?") if size is not None else "?"
            h = size.get("maxheight", "?") if size is not None else "?"
            zones = db.findall(".//zone")
            ws_zones = [z for z in zones if z.get("name") and not z.get("type-v2")]
            lines.append(f"- **{name}** ({w}×{h}, {len(ws_zones)} worksheet zones, {len(zones)} total zones)")

        return "\n".join(lines)
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #72: Add Layout Container to Dashboard
# =============================================================================

class AddDashboardContainerInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    dashboard_name: str = Field(..., description="Name of the dashboard")
    container_type: str = Field(..., description="Container type: 'horizontal' or 'vertical'")
    x: int = Field(default=0, description="X position")
    y: int = Field(default=0, description="Y position")
    w: int = Field(default=80000, description="Width")
    h: int = Field(default=80000, description="Height")

@mcp.tool(
    name="tableau_add_dashboard_container",
    description="Add a horizontal or vertical layout container to a dashboard for organizing worksheet zones."
)
async def tableau_add_dashboard_container(params: AddDashboardContainerInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        db = None
        for d in root.findall(".//dashboard"):
            if d.get("name") == params.dashboard_name:
                db = d
                break
        if db is None:
            return f"Error: Dashboard '{params.dashboard_name}' not found."

        ct = params.container_type.lower()
        if ct not in ("horizontal", "vertical"):
            return "Error: container_type must be 'horizontal' or 'vertical'."

        zones = db.find(".//zones")
        if zones is None:
            zones = etree.SubElement(db, "zones")

        existing_ids = [int(z.get("id", "0")) for z in zones.findall(".//zone") if z.get("id", "").isdigit()]
        new_id = str(max(existing_ids) + 1) if existing_ids else "100"

        zone = etree.SubElement(zones, "zone")
        zone.set("h", str(params.h))
        zone.set("id", new_id)
        zone.set("is-fixed", "false")
        zone.set("type-v2", "layout-flow")
        zone.set("w", str(params.w))
        zone.set("x", str(params.x))
        zone.set("y", str(params.y))

        if ct == "horizontal":
            zone.set("layoutDirection", "horizontal")
        else:
            zone.set("layoutDirection", "vertical")

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Added **{ct}** container to **{params.dashboard_name}**\n\n"
            f"**Zone ID:** {new_id} (use to add child zones)\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #73: Set Dashboard Device Layout
# =============================================================================

class SetDashboardDeviceInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    dashboard_name: str = Field(..., description="Name of the dashboard")
    size_type: str = Field(default="fixed", description="'fixed', 'automatic', 'range'")
    width: Optional[int] = Field(default=None, description="Width in pixels (for fixed)")
    height: Optional[int] = Field(default=None, description="Height in pixels (for fixed)")
    min_width: Optional[int] = Field(default=None, description="Min width (for range)")
    max_width: Optional[int] = Field(default=None, description="Max width (for range)")
    min_height: Optional[int] = Field(default=None, description="Min height (for range)")
    max_height: Optional[int] = Field(default=None, description="Max height (for range)")

@mcp.tool(
    name="tableau_set_dashboard_size",
    description="Set the dashboard size mode: fixed (specific pixels), automatic (fits window), or range (min/max bounds)."
)
async def tableau_set_dashboard_size(params: SetDashboardDeviceInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        db = None
        for d in root.findall(".//dashboard"):
            if d.get("name") == params.dashboard_name:
                db = d
                break
        if db is None:
            return f"Error: Dashboard '{params.dashboard_name}' not found."

        size = db.find("size")
        if size is None:
            size = etree.SubElement(db, "size")

        st = params.size_type.lower()
        if st == "fixed":
            w = params.width or 1000
            h = params.height or 800
            size.set("maxheight", str(h))
            size.set("maxwidth", str(w))
            size.set("minheight", str(h))
            size.set("minwidth", str(w))
            desc = f"Fixed {w}×{h}"
        elif st == "automatic":
            # Remove fixed constraints
            for attr in ["maxheight", "maxwidth", "minheight", "minwidth"]:
                if attr in size.attrib:
                    del size.attrib[attr]
            size.set("sizing-mode", "automatic")
            desc = "Automatic"
        elif st == "range":
            if params.min_width:
                size.set("minwidth", str(params.min_width))
            if params.max_width:
                size.set("maxwidth", str(params.max_width))
            if params.min_height:
                size.set("minheight", str(params.min_height))
            if params.max_height:
                size.set("maxheight", str(params.max_height))
            size.set("sizing-mode", "range")
            desc = f"Range {params.min_width or '?'}–{params.max_width or '?'} × {params.min_height or '?'}–{params.max_height or '?'}"
        else:
            return "Error: size_type must be 'fixed', 'automatic', or 'range'."

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Set dashboard size on **{params.dashboard_name}** → **{desc}**\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #74: Set Legend Visibility
# =============================================================================

class SetLegendInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name of the worksheet")
    legend_type: str = Field(default="color", description="Legend type: 'color', 'size', 'shape'")
    visible: bool = Field(default=True, description="True to show, False to hide")

@mcp.tool(
    name="tableau_set_legend",
    description="Show or hide a legend (color, size, shape) on a worksheet."
)
async def tableau_set_legend(params: SetLegendInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        ws = None
        for w in root.findall(".//worksheet"):
            if w.get("name") == params.worksheet_name:
                ws = w
                break
        if ws is None:
            return f"Error: Worksheet '{params.worksheet_name}' not found."

        style = ws.find("style")
        if style is None:
            style = etree.SubElement(ws, "style")

        legend_el_name = f"{params.legend_type}-legend"

        # Find or create style-rule for legend
        rule = None
        for r in style.findall("style-rule"):
            if r.get("element") == legend_el_name:
                rule = r
                break
        if rule is None:
            rule = etree.SubElement(style, "style-rule")
            rule.set("element", legend_el_name)

        # Set display format
        display_fmt = None
        for fmt in rule.findall("format"):
            if fmt.get("attr") == "display":
                display_fmt = fmt
                break
        if display_fmt is None:
            display_fmt = etree.SubElement(rule, "format")
            display_fmt.set("attr", "display")

        display_fmt.set("value", "true" if params.visible else "false")

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        action = "Shown" if params.visible else "Hidden"
        return (
            f"✅ {action} **{params.legend_type}** legend on **{params.worksheet_name}**\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #75: Set Worksheet Size
# =============================================================================

class SetWorksheetSizeInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name of the worksheet")
    fit: str = Field(default="standard", description="Size mode: 'standard', 'fit-width', 'fit-height', 'entire-view', 'fixed'")
    width: Optional[int] = Field(default=None, description="Width in pixels (for fixed)")
    height: Optional[int] = Field(default=None, description="Height in pixels (for fixed)")

@mcp.tool(
    name="tableau_set_worksheet_size",
    description="Set the worksheet size/fit mode: standard, fit-width, fit-height, entire-view, or fixed dimensions."
)
async def tableau_set_worksheet_size(params: SetWorksheetSizeInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        ws = None
        for w in root.findall(".//worksheet"):
            if w.get("name") == params.worksheet_name:
                ws = w
                break
        if ws is None:
            return f"Error: Worksheet '{params.worksheet_name}' not found."

        table = ws.find(".//table")
        if table is None:
            return "Error: No table element."

        view = table.find("view")
        if view is None:
            view = etree.SubElement(table, "view")

        fit_map = {
            "standard": "normal", "fit-width": "fit-width",
            "fit-height": "fit-height", "entire-view": "entire-view",
            "fixed": "fixed"
        }
        fit_val = fit_map.get(params.fit.lower())
        if not fit_val:
            return f"Error: Invalid fit. Use: {', '.join(fit_map.keys())}"

        view.set("fit", fit_val)
        if params.fit.lower() == "fixed":
            if params.width:
                view.set("width", str(params.width))
            if params.height:
                view.set("height", str(params.height))

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Set size mode on **{params.worksheet_name}** → **{params.fit}**\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Tool #76: Remove Annotation
# =============================================================================

class RemoveAnnotationInput(BaseModel):
    filepath: str = Field(..., description="Absolute path to a .twb or .twbx file", min_length=1)
    worksheet_name: str = Field(..., description="Name of the worksheet")
    text_match: Optional[str] = Field(default=None, description="Text to match for removal. None removes all.")

@mcp.tool(
    name="tableau_remove_annotation",
    description="Remove annotations from a worksheet. Specify text_match to remove a specific one, or omit to remove all."
)
async def tableau_remove_annotation(params: RemoveAnnotationInput) -> str:
    try:
        tree = _parse_workbook(params.filepath)
        root = tree.getroot()

        ws = None
        for w in root.findall(".//worksheet"):
            if w.get("name") == params.worksheet_name:
                ws = w
                break
        if ws is None:
            return f"Error: Worksheet '{params.worksheet_name}' not found."

        removed = 0
        for annotations in ws.findall(".//annotations"):
            for anno in list(annotations.findall("annotation")):
                if params.text_match:
                    text_parts = [r.text or "" for r in anno.findall(".//run")]
                    full_text = "".join(text_parts)
                    if params.text_match.lower() in full_text.lower():
                        annotations.remove(anno)
                        removed += 1
                else:
                    annotations.remove(anno)
                    removed += 1

        if removed == 0:
            return "No matching annotations found."

        _workbook_cache[os.path.expanduser(params.filepath)] = tree
        return (
            f"✅ Removed {removed} annotation(s) from **{params.worksheet_name}**\n\n"
            f"**Important:** Call `tableau_save_workbook` to persist."
        )
    except Exception as e:
        return f"Error: {type(e).__name__}: {e}"


# =============================================================================
# Main
# =============================================================================

if __name__ == "__main__":
    mcp.run(transport="stdio")
