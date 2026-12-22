
import * as React from "react";
import { createRoot } from "react-dom/client";
import App from "./components/App";
import {
  FluentProvider,
  webLightTheme,
} from "@fluentui/react-components";

/* global document, Office, module, require, HTMLElement */

const title = "WORD FORMAT ASSISTANT";

const rootElement: HTMLElement | null =
  document.getElementById("container");

const root = rootElement ? createRoot(rootElement) : undefined;

function getCommandId(): string | null {
  const params = new URLSearchParams(window.location.search);
  return params.get("command");
}

Office.onReady(() => {
  root?.render(
    <FluentProvider theme={webLightTheme}>
      <App title={title} commandId={getCommandId()} />
    </FluentProvider>
  );
});

if ((module as any).hot) {
  (module as any).hot.accept("./components/App", () => {
    const NextApp = require("./components/App").default;
    root?.render(
      <FluentProvider theme={webLightTheme}>
        <NextApp title={title} commandId={getCommandId()} />
      </FluentProvider>
    );
  });
}
