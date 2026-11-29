import { useEffect, useState, type ReactNode } from "react";
import { useShallow } from "zustand/react/shallow";

import { FullScreenLoader } from "../components/FullScreen";
import { useAppState } from "../state/appState";
import { useTeamsContext } from "../teams/TeamsContextProvider";
import { ConfigurationForm } from "./ConfigurationForm";
import { detectSpHost, isComplete, readConfigFromUrl, type TabConfiguration } from "./params";

/**
 * Loads the tab configuration from the URL search params into app state
 * (falling back to the Teams SharePoint site for spHost). If anything is
 * still missing, renders <ConfigurationForm>, which saves it into the tab's
 * contentUrl via pages.config.setConfig.
 */
export function ConfigurationContextProvider({ children }: { children: ReactNode }) {
  const { context } = useTeamsContext();
  const setAppState = useAppState((s) => s.setAppState);
  const config = useAppState(
    useShallow((s): TabConfiguration => ({ clientId: s.clientId, spHost: s.spHost, siteId: s.siteId, webId: s.webId }))
  );
  const [loaded, setLoaded] = useState(false);

  useEffect(() => {
    const fromUrl = readConfigFromUrl();
    setAppState({ ...fromUrl, spHost: fromUrl.spHost || detectSpHost(context) });
    setLoaded(true);
  }, [context, setAppState]);

  if (!loaded) return <FullScreenLoader />;
  if (!isComplete(config)) return <ConfigurationForm initial={config} />;
  return <>{children}</>;
}
