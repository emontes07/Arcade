const GRAPH_SCOPE = "https://graph.microsoft.com/.default";
const TOKEN_BUFFER_MS = 60 * 1000;

let tokenCache: { token: string; expiresAtMs: number } | null = null;

function getEnvConfig() {
  const required = {
    TENANT_ID: (process.env.TENANT_ID || "").trim(),
    CLIENT_ID: (process.env.CLIENT_ID || "").trim(),
    CLIENT_SECRET: (process.env.CLIENT_SECRET || "").trim(),
  };

  const missing = Object.entries(required)
    .filter(([, value]) => !value)
    .map(([name]) => name);

  if (missing.length > 0) {
    throw new Error(`Missing required environment variables: ${missing.join(", ")}`);
  }

  return {
    tenantId: required.TENANT_ID,
    clientId: required.CLIENT_ID,
    clientSecret: required.CLIENT_SECRET,
  };
}

export async function getAccessToken(): Promise<string> {
  if (tokenCache && tokenCache.expiresAtMs > Date.now() + TOKEN_BUFFER_MS) {
    return tokenCache.token;
  }

  const { tenantId, clientId, clientSecret } = getEnvConfig();
  const tokenUrl = `https://login.microsoftonline.com/${encodeURIComponent(tenantId)}/oauth2/v2.0/token`;

  const form = new URLSearchParams({
    client_id: clientId,
    client_secret: clientSecret,
    scope: GRAPH_SCOPE,
    grant_type: "client_credentials",
  });

  // eslint-disable-next-line no-console
  console.log("[auth] acquiring app-only token for tenant", tenantId);

  try {
    const response = await fetch(tokenUrl, {
      method: "POST",
      headers: {
        "Content-Type": "application/x-www-form-urlencoded",
      },
      body: form.toString(),
    });

    const raw = await response.text();
    if (!response.ok) {
      throw new Error(`Token request failed (${response.status}): ${raw}`);
    }

    let payload: Record<string, unknown> | null = null;
    try {
      payload = raw ? (JSON.parse(raw) as Record<string, unknown>) : null;
    } catch {
      throw new Error(`Token request failed (${response.status}): Invalid JSON token response`);
    }

    const accessToken = payload && typeof payload.access_token === "string" ? payload.access_token : "";
    if (!accessToken) {
      throw new Error(`Token request failed (${response.status}): missing access_token`);
    }

    const expiresInSeconds =
      payload && typeof payload.expires_in === "number"
        ? payload.expires_in
        : payload && typeof payload.expires_in === "string"
          ? Number.parseInt(payload.expires_in, 10)
          : 3600;

    const safeExpiresIn = Number.isFinite(expiresInSeconds) ? Math.max(300, expiresInSeconds) : 3600;
    tokenCache = {
      token: accessToken,
      expiresAtMs: Date.now() + safeExpiresIn * 1000,
    };

    return accessToken;
  } catch (err: unknown) {
    const message = err instanceof Error ? err.message : String(err);
    // eslint-disable-next-line no-console
    console.error("[auth] token acquisition failed:", message);
    throw err instanceof Error ? err : new Error(message);
  }
}

// Backward-compatible export name used in existing code.
export async function getGraphAccessToken(): Promise<string> {
  return getAccessToken();
}

