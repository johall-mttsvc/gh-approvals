import { HashRouter, Route, Routes } from "react-router";

import { AuthContextProvider } from "./auth/AuthContextProvider";
import { ErrorBoundary } from "./components/ErrorBoundary";
import { ConfigurationContextProvider } from "./configuration/ConfigurationContextProvider";
import { ConfigurationPage } from "./configuration/ConfigurationPage";
import { MainContent } from "./pages/MainContent";
import { TeamsContextProvider } from "./teams/TeamsContextProvider";
import { TrayClientProvider } from "./trays/TrayClientProvider";

/**
 * Routes (hash-based, so GitHub Pages serves one index.html):
 * - #/config  Teams tab settings dialog (manifest configurationUrl)
 * - #/?...    tab content; config comes from the search params on this route
 */
export default function App() {
  return (
    <ErrorBoundary>
      <TeamsContextProvider>
        <HashRouter>
          <Routes>
            <Route path="/config" element={<ConfigurationPage />} />
            <Route
              path="*"
              element={
                <ConfigurationContextProvider>
                  <AuthContextProvider>
                    <TrayClientProvider>
                      <MainContent />
                    </TrayClientProvider>
                  </AuthContextProvider>
                </ConfigurationContextProvider>
              }
            />
          </Routes>
        </HashRouter>
      </TeamsContextProvider>
    </ErrorBoundary>
  );
}
