# CATIA V5 MCP Server

An [MCP (Model Context Protocol)](https://modelcontextprotocol.io) server that lets AI assistants control **CATIA V5** via COM automation on Windows. Tested with CATIA V5-6R2020 (Student Edition and commercial releases).

## Features

18 tools covering the full design workflow:

| Tool | Description |
|------|-------------|
| `catia_connect` | Connect to a running CATIA V5 instance |
| `catia_get_application_info` | Get app name, open doc count, active document |
| `catia_list_documents` | List all open documents (type, path, saved status) |
| `catia_open_document` | Open a CATPart / CATProduct / CATDrawing from disk |
| `catia_new_part` | Create a new Part document |
| `catia_new_product` | Create a new Product assembly document |
| `catia_save_document` | Save a document to its current path |
| `catia_save_document_as` | Save to a new path (supports STEP, IGES, STL export) |
| `catia_close_document` | Close a document (optionally saving first) |
| `catia_activate_document` | Bring a document into focus |
| `catia_get_part_info` | Part number, revision, bodies, parameter count |
| `catia_get_parameters` | List all parameters in a Part or Product |
| `catia_set_parameter` | Set a parameter value and trigger update |
| `catia_get_mass_properties` | Mass, volume, area, density, centre of gravity (SPA) |
| `catia_get_product_tree` | Hierarchical assembly tree up to N levels deep |
| `catia_update_part` | Force geometry recompute after parameter changes |
| `catia_fit_all_in_view` | Zoom to fit all geometry in the 3D viewport |
| `catia_get_selection` | Read the currently selected objects in the viewport |

## Requirements

- Windows (COM automation is Windows-only)
- CATIA V5 installed and **running** before calling any tool
- Python 3.10+

## Installation

### 1. Clone the repository

```bash
git clone https://github.com/EyanM-eng/catia-v5-mcp.git
cd catia-v5-mcp
```

### 2. Install dependencies

```bash
pip install mcp[cli] pywin32 pydantic
```

Or install from the project file:

```bash
pip install -e .
```

### 3. Configure Claude Desktop

Add the server to your `claude_desktop_config.json`:

**Location:**
- Windows: `%APPDATA%\Claude\claude_desktop_config.json`

```json
{
  "mcpServers": {
    "catia-v5": {
      "command": "python",
      "args": ["C:\\path\\to\\catia-v5-mcp\\server.py"]
    }
  }
}
```

Replace `C:\\path\\to\\catia-v5-mcp` with the actual path where you cloned the repo.

### 4. Restart Claude Desktop

After saving the config, fully quit and reopen Claude Desktop. The CATIA tools will appear automatically.

## Usage

1. Start CATIA V5
2. Open Claude Desktop
3. Call `catia_connect` first — every session must start with this
4. Use any other tool freely after connecting

### Example prompts

- *"Connect to CATIA and list all open documents"*
- *"Get the parameters of Part1.CATPart and set Width to 75 mm"*
- *"Create a new part called Bracket and save it to C:\Models\bracket.CATPart"*
- *"Show me the full assembly tree of my product"*
- *"Compute the mass of the active part"*

## Unit conventions

CATIA's COM API uses SI units internally:

| Quantity | Unit |
|----------|------|
| Length | meters (50 mm → `0.05`) |
| Angle | radians (45° → `0.7854`) |
| Mass | kilograms |

## Limitations

- Windows only (requires `pywin32` and COM)
- CATIA V5 must be open before the MCP server starts
- Mass properties require a material to be applied to the part for accurate results
- Sketch / feature creation is not yet supported (read/write of existing parameters only)

## License

MIT
