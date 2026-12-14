# @docxkit/mcp

MCP (Model Context Protocol) server for docx-kit. Exposes tools for AI assistants to create, validate, and apply document templates.

## Installation

```bash
npm install @docxkit/mcp @modelcontextprotocol/sdk zod
```

## Usage

```ts
import { createDocxKitServer } from '@docxkit/mcp'
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js'

const server = await createDocxKitServer()
await server.connect(new StdioServerTransport())
```
