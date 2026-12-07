# 📊 Shreya Patil Excel MCP Server

### Universal Excel Automation Server | Python | FastMCP | MCP | OpenPyXL | Pandas

[![PyPI version](https://img.shields.io/pypi/v/shreya-patil-excel-mcp-server)](https://pypi.org/project/shreya-patil-excel-mcp-server/)
[![Python](https://img.shields.io/badge/Python-3.13+-blue.svg)](https://www.python.org/)
[![MCP](https://img.shields.io/badge/Protocol-MCP-green.svg)](https://modelcontextprotocol.io/)
[![FastMCP](https://img.shields.io/badge/Built%20With-FastMCP-orange.svg)](https://github.com/jlowin/fastmcp)
[![License](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

**Shreya Patil Excel MCP Server** is a Python-based Model Context Protocol (MCP) server that enables AI assistants and MCP-compatible clients to interact with Excel workbooks through structured tools.

It provides a simple and reusable interface for creating Excel files, managing worksheets, reading and writing data, creating tables, and generating data summaries.

The goal is to make Excel operations accessible to AI agents and automation workflows without manually interacting with spreadsheets.

---

## 🚀 Features

- 📁 Create new Excel workbooks.
- 📂 List available Excel files.
- 📑 List worksheets within a workbook.
- ➕ Create new worksheets.
- 📖 Read worksheet data.
- ✍️ Write data into worksheets.
- 📊 Create structured Excel tables.
- 📈 Generate worksheet summaries.
- 🔌 Integrate with MCP-compatible AI clients.
- 🤖 Use with LangChain and agentic AI workflows.

---

## 🛠️ Tech Stack

| Technology | Purpose |
|---|---|
| Python | Core programming language |
| FastMCP | MCP server development |
| Model Context Protocol | AI-client/server communication |
| OpenPyXL | Excel workbook operations |
| Pandas | Data processing and summarization |
| LangChain MCP Adapters | LangChain client integration |

---

## 📦 Installation

Install the package from PyPI:

```bash
pip install shreya-patil-excel-mcp-server
```

Alternatively, run the server directly using `uvx`:

```bash
uvx shreya-patil-excel-mcp-server
```

**PyPI:** https://pypi.org/project/shreya-patil-excel-mcp-server/

---

## 🔧 Available MCP Tools

The server currently provides eight tools:

| No. | Tool Name | Description |
|---|---|---|
| 1 | `create_excel_file` | Creates a new Excel workbook. |
| 2 | `list_excel_files` | Lists available Excel files. |
| 3 | `list_sheets` | Lists worksheets in a workbook. |
| 4 | `create_sheet` | Creates a new worksheet. |
| 5 | `read_sheet` | Reads data from a worksheet. |
| 6 | `write_data` | Writes data into a worksheet. |
| 7 | `create_table` | Creates a structured Excel table. |
| 8 | `summarize_sheet` | Generates a summary of worksheet data. |

---

## 🔌 MCP Client Configuration

You can connect this server to an MCP-compatible client using STDIO transport.

Example configuration:

```json
{
  "mcpServers": {
    "excel-server": {
      "command": "uvx",
      "args": [
        "shreya-patil-excel-mcp-server"
      ]
    }
  }
}
```

This configuration can be adapted for MCP clients that support STDIO server connections.

---

## 🦜 LangChain Integration

You can also connect the Excel MCP Server with LangChain using `langchain-mcp-adapters`.

### 1. Install dependencies

```bash
pip install langchain-mcp-adapters
```

### 2. Create `client.py`

```python
import asyncio

from langchain_mcp_adapters.client import MultiServerMCPClient


client = MultiServerMCPClient(
    {
        "excel_server": {
            "transport": "stdio",
            "command": "uvx",
            "args": [
                "shreya-patil-excel-mcp-server"
            ]
        }
    }
)


async def main():

    print("Connecting to Excel MCP Server...")

    tools = await client.get_tools()

    print("\nSuccessfully connected!")

    print(f"Total tools available: {len(tools)}")

    for tool in tools:
        print(f"\nTool Name: {tool.name}")
        print(f"Description: {tool.description}")
        print(f"Arguments: {tool.args}")


if __name__ == "__main__":
    asyncio.run(main())
```

### 3. Run the client

```bash
python client.py
```

The client will connect to the published Excel MCP server and retrieve its available tools.

---

## 📂 Project Structure

```text
Excel_MCP_Server/
│
├── Src/
│   └── excel_mcp_server/
│       ├── __init__.py
│       ├── main.py
│       └── tools.py
│
├── README.md
├── pyproject.toml
├── uv.lock
├── .gitignore
└── LICENSE
```

---

## 💡 Use Cases

This MCP server can be used to build:

- AI-powered Excel assistants.
- Automated spreadsheet management systems.
- Agentic AI workflows for Excel operations.
- Data analysis assistants.
- LangGraph-based data automation agents.
- AI applications that interact with structured spreadsheet data.

---

## 🔮 Future Enhancements

- Advanced Excel formatting.
- Formula generation and execution.
- Multiple workbook operations.
- Advanced data analysis.
- Excel chart generation.
- Integration with more AI agents and MCP clients.

---

## 🤝 Contributing

Contributions, suggestions, and bug reports are welcome!

1. Fork this repository.
2. Create a new branch.
3. Make your changes.
4. Submit a Pull Request.

For major changes, please open an issue first to discuss your ideas.

---

## 👩‍💻 Author

**Shreya Gurbas Patil**

Third-Year B.Tech Computer Science Student

AI/ML | Data Science | Generative AI | Agentic AI

- GitHub: https://github.com/Shreya9996/shreya-patil-excel-mcp-server.git
- PyPI: https://pypi.org/project/shreya-patil-excel-mcp-server/

---

## ⭐ Support

If you find this project useful, consider giving it a ⭐ on GitHub!

**Built with Python and FastMCP to make Excel automation accessible to AI agents.**
