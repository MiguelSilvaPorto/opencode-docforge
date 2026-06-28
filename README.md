# OpenCode DocForge

Suite de ferramentas MCP para criação e manipulação de documentos Office (Word, Excel, PowerPoint) e PDF para o ecossistema OpenCode.

## Componentes

- **Office MCP Server** — servidor MCP com 60+ ferramentas para Word, Excel, PowerPoint, PDF e OCR
- **Office Agent** — agente OpenCode especializado em documentos, em português brasileiro
- **Instalador Multi-Método** — script com fallback automático entre pip, conda, uv, pipx e git clone

## Estrutura

```
├── scripts/
│   ├── office_mcp.py              # Servidor MCP Office
│   ├── install-office-deps.ps1    # Instalador PowerShell (multi-método)
│   └── install-office-deps.bat    # Entry point do instalador
├── .opencode/
│   └── opencode.jsonc             # Configuração MCP + agentes
└── README.md
```

## Instalação

```bash
# 1. Instalar dependências Python
.\scripts\install-office-deps.bat

# 2. Adicionar ao opencode.jsonc:
```

```jsonc
{
  "mcp": {
    "office-mcp": {
      "type": "local",
      "command": ["python", "caminho/para/scripts/office_mcp.py"],
      "enabled": true
    }
  }
}
```

## Requisitos

- Python 3.10+
- Windows (para pywin32, COM, VBA, Power Query)
