import { AuthContextProvider } from "./auth/AuthContextProvider";
import { ErrorBoundary } from "./components/ErrorBoundary";
import { ConfigurationContextProvider } from "./configuration/ConfigurationContextProvider";
import { MainContent } from "./pages/MainContent";
import { TeamsContextProvider } from "./teams/TeamsContextProvider";

export default function App() {
  return (
    <ErrorBoundary>
      <TeamsContextProvider>
        <ConfigurationContextProvider>
          <AuthContextProvider>
            <MainContent />
          </AuthContextProvider>
        </ConfigurationContextProvider>
      </TeamsContextProvider>
    </ErrorBoundary>
  );
}
