import { useEffect, useState, type ReactNode } from "react";
import { useSearchParams } from "react-router";
import { useShallow } from "zustand/react/shallow";

import { FullScreenError, FullScreenLoader } from "../components/FullScreen";
import { useAppState } from "../state/appState";
import { isComplete, readConfig, type TabConfiguration } from "./params";

/**
 * Loads the tab configuration from the hash route's search params
 * (#/?clientId=...&type=...&{that type's keys}, written into the tab's
 * contentUrl by the #/config settings page) into app state.
 */
export function ConfigurationContextProvider({ children }: { children: ReactNode }) {
  const [searchParams] = useSearchParams();
  const setAppState = useAppState((s) => s.setAppState);
  const config = useAppState(
    useShallow(
      (s): TabConfiguration => ({
        clientId: s.clientId,
        type: s.type,
        driveId: s.driveId,
        spHost: s.spHost,
        siteId: s.siteId,
        webId: s.webId,
      })
    )
  );
  const [loaded, setLoaded] = useState(false);

  useEffect(() => {
    setAppState(readConfig(searchParams));
    setLoaded(true);
  }, [searchParams, setAppState]);

  if (!loaded) return <FullScreenLoader />;
  if (!isComplete(config)) {
    return (
      <FullScreenError
        title="This tab isn't configured"
        error="Open the tab's menu (˅ next to its name) and choose Settings to set it up."
      />
    );
  }
  return <>{children}</>;
}
