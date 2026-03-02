type TokenCache = {
  accessToken: string;
  expiresAtMs: number;
};

const GRAPH_SCOPE = "https://graph.microsoft.com/.default";
const TOKEN_BUFFER_MS = 60 * 1000;
let tokenCache: TokenCache | null = null;

function requiredEnv(name: string): string {
  const value = (process.env[name] || "").trim();
  if (!value) {
    throw new Error(`Missing required environment variable: ${name}`);
  }
  return value;
}

export async function getGraphAccessToken(): Promise<string> {
  if (tokenCache && tokenCache.expiresAtMs > Date.now() + TOKEN_BUFFER_MS) {
    return tokenCache.accessToken;
  }

  const tenantId = requiredEnv("TENANT_ID");
  const clientId = requiredEnv("CLIENT_ID");
  const clientSecret = requiredEnv("CLIENT_SECRET");

  const tokenUrl = `https://login.microsoftonline.com/${encodeURIComponent(tenantId)}/oauth2/v2.0/token`;
  const body = new URLSearchParams({
    client_id: clientId,
    client_secret: clientSecret,
    grant_type: "client_credentials",
    scope: GRAPH_SCOPE,
  });

  const response = await fetch(tokenUrl, {
    method: "POST",
    headers: {
      "Content-Type": "application/x-www-form-urlencoded",
    },
    body: body.toString(),
  });

  const raw = await response.text();
  let payload: Record<string, unknown> | null = null;
  try {
    payload = JSON.parse(raw) as Record<string, unknown>;
  } catch {
    payload = null;
  }

  if (!response.ok) {
    const message =
      payload && typeof payload.error_description === "string"
        ? payload.error_description
        : raw || "Failed to acquire Graph access token";
    throw new Error(`Graph auth failed (${response.status}): ${message}`);
  }

  const accessToken = payload && typeof payload.access_token === "string" ? payload.access_token : "";
  const expiresInSeconds =
    payload && typeof payload.expires_in === "number"
      ? payload.expires_in
      : payload && typeof payload.expires_in === "string"
        ? Number.parseInt(payload.expires_in, 10)
        : 3600;

  if (!accessToken) {
    throw new Error("Graph auth failed: token response missing access_token");
  }

  tokenCache = {
    accessToken,
    expiresAtMs: Date.now() + Math.max(300, Number.isFinite(expiresInSeconds) ? expiresInSeconds : 3600) * 1000,
  };

  return accessToken;
}

