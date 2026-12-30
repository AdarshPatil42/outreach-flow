import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import { StrictMode } from "react";
import { createRoot } from "react-dom/client";
import { App } from "./components/App";

const rootElement = document.getElementById("root");

if (!rootElement) {
  throw new Error("Root container element '#root' was not found in taskpane.html.");
}

const root = createRoot(rootElement);

root.render(
  <StrictMode>
    <FluentProvider theme={webLightTheme}>
      <App />
    </FluentProvider>
  </StrictMode>
);
