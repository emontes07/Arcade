import * as React from "react";
import { StrictMode } from "react";
import { createRoot } from "react-dom/client";
import { FluentProvider, teamsDarkTheme, teamsLightTheme } from "@fluentui/react-components";
import "./App.css";
import App from "./App";

type ThemeMode = "light" | "dark";

function getInitialThemeMode(): ThemeMode {
  if (typeof window === "undefined" || !window.matchMedia) {
    return "light";
  }
  return window.matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light";
}

function RootApp() {
  const [themeMode, setThemeMode] = React.useState<ThemeMode>(getInitialThemeMode);

  React.useEffect(() => {
    document.body.setAttribute("data-app-theme", themeMode);
  }, [themeMode]);

  const theme = themeMode === "dark" ? teamsDarkTheme : teamsLightTheme;

  return (
    <FluentProvider theme={theme}>
      <App
        themeMode={themeMode}
        onToggleTheme={() => setThemeMode((prev) => (prev === "light" ? "dark" : "light"))}
      />
    </FluentProvider>
  );
}

createRoot(document.getElementById("root")!).render(
  <StrictMode>
    <RootApp />
  </StrictMode>
);
