import * as React from "react";

import {
  AppSettings,
  fetchAppSettings,
  getCachedAppSettings,
  getDefaultAppSettings,
} from "../data/adminSettings";

export function useAppSettings() {
  const [settings, setSettings] = React.useState<AppSettings>(() => getCachedAppSettings() || getDefaultAppSettings());
  const [isLoading, setIsLoading] = React.useState(false);

  const reload = React.useCallback(async () => {
    setIsLoading(true);
    const next = await fetchAppSettings();
    setSettings(next);
    setIsLoading(false);
    return next;
  }, []);

  React.useEffect(() => {
    void reload();
  }, [reload]);

  return {
    settings,
    isLoading,
    reload,
  };
}
