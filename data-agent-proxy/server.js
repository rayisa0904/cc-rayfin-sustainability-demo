import express from "express";
import { DefaultAzureCredential } from "@azure/identity";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StreamableHTTPClientTransport } from "@modelcontextprotocol/sdk/client/streamableHttp.js";
import { CallToolResultSchema, ListToolsResultSchema } from "@modelcontextprotocol/sdk/types.js";

const app = express();
const port = process.env.PORT || 8080;

const allowedOrigin =
  process.env.ALLOWED_ORIGIN || "https://brave-coral-177aed1d36-centralus.webapp.fabricapps.net";
const workspaceId = process.env.FABRIC_WORKSPACE_ID || "5bd3739d-fb59-433e-9a1a-b2ff99327412";
const dataAgentId = process.env.FABRIC_DATA_AGENT_ID || "d9f9f277-a29b-4241-add2-6e393dabf623";
const mcpServerUrl =
  process.env.FABRIC_DATA_AGENT_MCP_URL ||
  `https://api.fabric.microsoft.com/v1/mcp/workspaces/${workspaceId}/dataagents/${dataAgentId}/agent`;

const credential = new DefaultAzureCredential();

app.use(express.json({ limit: "64kb" }));
app.use((req, res, next) => {
  res.header("Access-Control-Allow-Origin", allowedOrigin);
  res.header("Vary", "Origin");
  res.header("Access-Control-Allow-Headers", "Content-Type");
  res.header("Access-Control-Allow-Methods", "GET,POST,OPTIONS");
  if (req.method === "OPTIONS") {
    res.sendStatus(204);
    return;
  }
  next();
});

app.get("/health", (_req, res) => {
  res.json({ status: "ok", mcpServerUrl });
});

app.post("/api/data-agent/ask", async (req, res) => {
  const question = typeof req.body?.question === "string" ? req.body.question.trim() : "";
  const selectedRegion = typeof req.body?.selectedRegion === "string" ? req.body.selectedRegion : "All";

  if (!question) {
    res.status(400).json({ error: "Question is required." });
    return;
  }

  try {
    const answer = await askFabricDataAgent(question, selectedRegion);
    res.json(answer);
  } catch (error) {
    console.error("Fabric Data Agent MCP call failed", error);
    res.status(502).json({
      error: error instanceof Error ? error.message : "Fabric Data Agent MCP call failed.",
    });
  }
});

async function askFabricDataAgent(question, selectedRegion) {
  const token = await credential.getToken("https://api.fabric.microsoft.com/.default");
  if (!token?.token) {
    throw new Error("Unable to acquire Fabric token.");
  }

  const client = new Client({ name: "cc-rayfin-sustainability-proxy", version: "1.0.0" });
  const transport = new StreamableHTTPClientTransport(new URL(mcpServerUrl), {
    requestInit: {
      headers: {
        Authorization: `Bearer ${token.token}`,
      },
    },
  });

  try {
    await client.connect(transport);
    const tools = await client.request({ method: "tools/list", params: {} }, ListToolsResultSchema);
    const tool = tools.tools[0];
    if (!tool) {
      throw new Error("The Fabric Data Agent did not expose an MCP tool.");
    }

    const questionArg = Object.keys(tool.inputSchema?.properties ?? {})[0] ?? "userQuestion";
    const result = await client.request(
      {
        method: "tools/call",
        params: {
          name: tool.name,
          arguments: {
            [questionArg]: buildScopedQuestion(question, selectedRegion),
          },
        },
      },
      CallToolResultSchema,
    );

    return {
      answer: extractTextContent(result),
      toolName: tool.name,
      sources: [
        "SustainabilityReportDataAgent",
        "ESG semantic model · certified",
        "Row-level security: UK / DE / FR",
      ],
    };
  } finally {
    await transport.close();
  }
}

function buildScopedQuestion(question, selectedRegion) {
  const regionScope = selectedRegion === "All" ? "all countries" : selectedRegion;
  return [
    "You are answering from the Computacenter sustainability report demo.",
    "Customer: Northwind Manufacturing Group.",
    "Reporting scope: FY2024-FY2025, Scope 1, Scope 2, Scope 3, UK, Germany and France.",
    `Current page filter: ${regionScope}.`,
    `User question: ${question}`,
  ].join("\n");
}

function extractTextContent(result) {
  return (result.content ?? [])
    .filter((block) => block.type === "text" && typeof block.text === "string")
    .map((block) => block.text)
    .join("\n")
    .trim();
}

app.listen(port, () => {
  console.log(`Fabric Data Agent MCP proxy listening on port ${port}`);
});
