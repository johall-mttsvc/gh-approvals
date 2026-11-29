import { StrictMode } from "react";
import { createRoot } from "react-dom/client";
import { MantineProvider, createTheme } from "@mantine/core";

import "@mantine/core/styles.css";

import App from "./App";
import { AppVersion } from "./components/AppVersion";

const theme = createTheme({});

createRoot(document.getElementById("root")!).render(
  <StrictMode>
    <MantineProvider theme={theme} defaultColorScheme="auto">
      <App />
      <AppVersion />
    </MantineProvider>
  </StrictMode>
);
