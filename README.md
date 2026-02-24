# Tableau Local MCP Server

A [Model Context Protocol (MCP)](https://modelcontextprotocol.io/) server that enables AI assistants like Claude to programmatically read, modify, and query Tableau workbook files (`.twb` and `.twbx`) on your local filesystem.

![Python](https://img.shields.io/badge/Python-3.10+-blue?logo=python&logoColor=white)
![MCP](https://img.shields.io/badge/MCP-1.0+-green)
![License](https://img.shields.io/badge/License-MIT-yellow)
![Tools](https://img.shields.io/badge/Tools-23-purple)

---

## What It Does

This MCP server gives AI assistants direct access to Tableau workbook internals. Instead of manually editing XML or clicking through Tableau Desktop menus, you can ask Claude to:

- **Inspect** workbook structure, fields, calculated fields, parameters, and sets
- **Create** calculated fields, parameters, sets, groups, bins, aliases, and folders
- **Modify** connections, parameter values, field formatting
- **Query** embedded Hyper extract data using SQL
- **Save** with automatic backup creation

All 23 tools work on both `.twb` (plain XML) and `.twbx` (packaged ZIP) formats.

---

## Tools Overview

| Category | Tools | Description |
|----------|-------|-------------|
| **Structure & Metadata** | 5 | Read workbook structure, list fields, calculated fields, parameters, sets |
| **Calculated Fields** | 2 | Add and remove calculated fields with Tableau formulas |
| **Parameters** | 3 | Add, modify, and remove workbook parameters (range/list/all) |
| **Sets** | 2 | Create manual or Top N sets; remove sets |
| **Groups & Bins** | 2 | Create custom dimension groups and numeric bin fields |
| **Formatting & Organization** | 4 | Number formats, aliases, folders, datasource filters |
| **Connection Management** | 2 | Modify datasource connections; save workbook with backup |
| **Hyper Data Query** | 3 | List tables, describe schemas, run SQL against extracts |

<details>
<summary><strong>Full Tool List (23 tools)</strong></summary>

### Read Tools
| Tool | Description |
|------|-------------|
| `tableau_read_workbook_structure` | Parse workbook: datasources, worksheets, dashboards, calc fields summary |
| `tableau_list_fields` | List all fields with data type, role (dimension/measure), and calculated flag |
| `tableau_list_calculated_fields` | List calculated fields with their Tableau formulas |
| `tableau_list_parameters` | List parameters with values, types, and domain constraints |
| `tableau_list_sets` | List sets with type (manual/Top N) and member configuration |

### Write Tools
| Tool | Description |
|------|-------------|
| `tableau_add_calculated_field` | Add a calculated field with custom formula |
| `tableau_remove_calculated_field` | Remove a calculated field (native columns protected) |
| `tableau_add_parameter` | Create range, list, or all-value parameters |
| `tableau_modify_parameter` | Update parameter value, range, or allowed values |
| `tableau_remove_parameter` | Delete a parameter |
| `tableau_add_set` | Create manual (member list) or Top N sets |
| `tableau_remove_set` | Delete a set |
| `tableau_add_group` | Create custom groups (e.g., states → regions) |
| `tableau_add_bin` | Create numeric bins (e.g., Sales → $0–$1K, $1K–$2K) |
| `tableau_format_field` | Set number/date format (e.g., `$#,##0`, `0.0%`) |
| `tableau_add_alias` | Rename dimension values for display |
| `tableau_organize_folders` | Group fields into folders in the data pane |
| `tableau_add_datasource_filter` | Add include/exclude filters at datasource level |
| `tableau_modify_connection` | Change server, database, port, or file path |
| `tableau_save_workbook` | Save workbook with timestamped `.bak` backup |

### Hyper Data Query Tools
| Tool | Description |
|------|-------------|
| `tableau_list_hyper_tables` | List all tables/schemas in a `.hyper` extract |
| `tableau_describe_hyper_table` | Show columns, types, row count, and sample data |
| `tableau_query_hyper` | Run SQL queries with full SELECT/WHERE/GROUP BY/JOIN support |

</details>

---

## Prerequisites

- **Python 3.10+**
- **Tableau Hyper API** — requires a compatible OS (macOS, Windows, or Linux x86_64)
- **Claude Desktop** (or any MCP-compatible client)

---

## Installation

### 1. Clone the repository

```bash
git clone https://github.com/evgenyovchar/tableau-local-mcp.git
cd tableau-local-mcp
```

### 2. Create a virtual environment (recommended)

```bash
python3 -m venv venv
source venv/bin/activate  # macOS/Linux
# or: venv\Scripts\activate  # Windows
```

### 3. Install dependencies

```bash
pip install -r requirements.txt
```

### 4. Verify installation

```bash
python server.py
# Should start the MCP server via stdio (will wait for input from an MCP client)
```

---

## Configuration

### Claude Desktop

Add the server to your Claude Desktop configuration file:

**macOS**: `~/Library/Application Support/Claude/claude_desktop_config.json`  
**Windows**: `%APPDATA%\Claude\claude_desktop_config.json`

```json
{
  "mcpServers": {
    "tableau_local": {
      "command": "python",
      "args": ["/absolute/path/to/tableau-local-mcp/server.py"],
      "env": {}
    }
  }
}
```

> **Tip**: If using a virtual environment, point `command` to the venv's Python:
> ```json
> "command": "/absolute/path/to/tableau-local-mcp/venv/bin/python"
> ```

After saving, **restart Claude Desktop** to pick up the new server.

---

## Usage Examples

Once configured, you can interact with Tableau workbooks through natural language in Claude:

### Explore a workbook
> "Read the structure of my Superstore workbook at ~/Documents/My Tableau Repository/Workbooks/Superstore.twbx"

### Add a calculated field
> "Add a Profit Margin calculated field using the formula [Profit] / [Sales] to the Superstore workbook"

### Create parameter
> "Add a Discount Threshold parameter with range 0 to 1, step 0.05, default 0.2"

### Query extract data
> "How many orders are there per category? Query the Hyper extract in Superstore.twbx"

### Batch modifications
> "Add a Region Groups group that maps states to Northeast, Southeast, West Coast, and Midwest — then add a Sales bin at $500 intervals — then format Profit as currency — then save"

---

## How It Works

```
Claude Desktop ←→ MCP Protocol (stdio) ←→ server.py
                                              │
                                    ┌─────────┼─────────┐
                                    │         │         │
                                  lxml    Hyper API   Python
                                    │         │       stdlib
                              .twb/.twbx   .hyper    zipfile
                              XML editing  SQL query  archive
```

- **XML Modification**: Uses `lxml` to parse and modify Tableau's XML structure inside `.twb` files. Handles the specific XML schema requirements for each element type (columns, groups, sets, parameters, etc.).
- **TWBX Support**: Automatically extracts `.twb` from `.twbx` ZIP archives for editing, and properly re-zips when saving.
- **Hyper Queries**: Uses the official Tableau Hyper API to run SQL queries against embedded `.hyper` extract files.
- **Backup Safety**: Creates timestamped `.bak` files before overwriting any workbook.

---

## Important Notes

- **Save workflow**: All modification tools operate in memory. Call `tableau_save_workbook` to persist changes to disk.
- **Datasource auto-selection**: If a workbook has only one datasource, it's automatically selected. Otherwise, the tool prompts you to specify which one.
- **Absolute paths required**: All tools expect absolute file paths to workbook files.
- **Backup by default**: `tableau_save_workbook` creates a `.bak` backup before overwriting. Disable with `create_backup: false`.

---

## Project Structure

```
tableau-local-mcp/
├── server.py           # MCP server with all 23 tools
├── requirements.txt    # Python dependencies
├── README.md           # This file
├── LICENSE             # MIT License
└── .gitignore          # Python/OS gitignore
```

---

## Tech Stack

- **Python 3.10+** — server runtime
- **[MCP SDK](https://github.com/modelcontextprotocol/python-sdk)** (`mcp`) — Model Context Protocol framework
- **[lxml](https://lxml.de/)** — fast XML parsing and manipulation
- **[Tableau Hyper API](https://help.tableau.com/current/api/hyper_api/en-us/index.html)** — SQL queries on `.hyper` extract files
- **[Pydantic](https://docs.pydantic.dev/)** — input validation and schema definitions

---

## Contributing

Contributions are welcome! Please:

1. Fork the repository
2. Create a feature branch (`git checkout -b feature/my-feature`)
3. Commit your changes (`git commit -m 'Add my feature'`)
4. Push to the branch (`git push origin feature/my-feature`)
5. Open a Pull Request

---

## License

This project is licensed under the MIT License — see the [LICENSE](LICENSE) file for details.

---

## Acknowledgments

- [Anthropic](https://www.anthropic.com/) for Claude and the MCP protocol
- [Tableau](https://www.tableau.com/) for the Hyper API
- Built with assistance from Claude
