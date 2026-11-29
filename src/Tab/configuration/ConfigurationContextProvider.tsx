import { useEffect, useState, type ReactNode } from "react";
import { pages } from "@microsoft/teams-js";
import { useShallow } from "zustand/react/shallow";

import { FullScreenLoader } from "../components/FullScreen";
import { useAppState } from "../state/appState";
import { useTeamsContext } from "../teams/TeamsContextProvider";
import { ConfigurationForm } from "./ConfigurationForm";
import { detectSpHost, isComplete, readConfigFromUrl, type TabConfiguration } from "./params";

/** Config saved by setConfig, read back from Teams in case it loaded the manifest URL instead. */
async function readConfigFromTeams(): Promise<Partial<TabConfiguration>> {
  try {
    const saved = await pages.getConfig();
    console.info("[config] Teams saved config:", saved);
    return saved?.contentUrl ? readConfigFromUrl(new URL(saved.contentUrl).search) : {};
  } catch (error) {
    console.warn("[config] pages.getConfig failed:", error);
    return {};
  }
}

/**
 * Loads the tab configuration into app state: first from this page's URL
 * search params, then from the contentUrl Teams saved for the tab (falling
 * back to the Teams SharePoint site for spHost). If anything is still
 * missing, renders <ConfigurationForm>, which saves it via pages.config.setConfig.
 */
export function ConfigurationContextProvider({ children }: { children: ReactNode }) {
  const { context } = useTeamsContext();
  const setAppState = useAppState((s) => s.setAppState);
  const config = useAppState(
    useShallow((s): TabConfiguration => ({ clientId: s.clientId, spHost: s.spHost, siteId: s.siteId, webId: s.webId }))
  );
  const [loaded, setLoaded] = useState(false);

  useEffect(() => {
    let cancelled = false;

    (async () => {
      console.info("[config] loaded at", window.location.href);
      let found = readConfigFromUrl();
      if (!isComplete({ clientId: "", spHost: "", siteId: "", webId: "", ...found })) {
        found = { ...(await readConfigFromTeams()), ...found };
      }
      if (cancelled) return;
      setAppState({ ...found, spHost: found.spHost || detectSpHost(context) });
      setLoaded(true);
    })();

    return () => {
      cancelled = true;
    };
  }, [context, setAppState]);

  if (!loaded) return <FullScreenLoader />;
  if (!isComplete(config)) return <ConfigurationForm initial={config} />;
  return <>{children}</>;
}
