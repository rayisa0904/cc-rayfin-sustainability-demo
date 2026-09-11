# Fabric Data Agent MCP Proxy

Small Node.js proxy used by the Rayfin/Fabric demo app to call the published Fabric Data Agent MCP endpoint.

The browser app calls `POST /api/data-agent/ask`; the proxy uses Azure managed identity to acquire a Fabric token and invokes:

`https://api.fabric.microsoft.com/v1/mcp/workspaces/5bd3739d-fb59-433e-9a1a-b2ff99327412/dataagents/d9f9f277-a29b-4241-add2-6e393dabf623/agent`

This follows the Azure-Samples `agentic-app-with-fabric` pattern: the UI does not call the Fabric Data Agent directly; a backend acts as the MCP client.
