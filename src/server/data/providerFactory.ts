import { IDataProvider } from "./IDataProvider";
import { LocalDataProvider } from "./LocalDataProvider";
import { SharePointDataProvider } from "./SharePointDataProvider";

let cachedProvider: IDataProvider | null = null;
let cachedMode: string | null = null;
let loggedMode: string | null = null;

export function getDataProviderMode(): "local" | "sharepoint" {
  return (process.env.DATA_PROVIDER || "local").trim().toLowerCase() === "sharepoint"
    ? "sharepoint"
    : "local";
}

export function getDataProvider(): IDataProvider {
  const mode = getDataProviderMode();

  if (cachedProvider && cachedMode === mode) {
    return cachedProvider;
  }

  if (mode === "sharepoint") {
    if (loggedMode !== mode) {
      // eslint-disable-next-line no-console
      console.info("[prompts] Data provider: sharepoint");
      loggedMode = mode;
    }
    cachedProvider = new SharePointDataProvider();
    cachedMode = mode;
    return cachedProvider;
  }

  if (loggedMode !== "local") {
    // eslint-disable-next-line no-console
    console.info("[prompts] Data provider: local");
    loggedMode = "local";
  }
  cachedProvider = new LocalDataProvider();
  cachedMode = "local";
  return cachedProvider;
}
