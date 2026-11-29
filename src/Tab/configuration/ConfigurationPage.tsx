import { useEffect, useState } from "react";
import { pages } from "@microsoft/teams-js";

import { FullScreenLoader } from "../components/FullScreen";
import { useTeamsContext } from "../teams/TeamsContextProvider";
import { ConfigurationForm } from "./ConfigurationForm";
import { EMPTY_CONFIG, detectSpHost, readConfigFromHashUrl, type TabConfiguration } from "./params";

/**
 * #/config — the manifest's configurationUrl. Prefills from the tab's
 * current contentUrl when reconfiguring an existing tab.
 */
export function ConfigurationPage() {
  const { context } = useTeamsContext();
  const [initial, setInitial] = useState<TabConfiguration>();

  useEffect(() => {
    let cancelled = false;
    pages
      .getConfig()
      .then((saved) => (saved?.contentUrl ? readConfigFromHashUrl(saved.contentUrl) : {}))
      .catch((): Partial<TabConfiguration> => ({}))
      .then((existing: Partial<TabConfiguration>) => {
        if (cancelled) return;
        setInitial({ ...EMPTY_CONFIG, ...existing, spHost: existing.spHost || detectSpHost(context) });
      });
    return () => {
      cancelled = true;
    };
  }, [context]);

  if (!initial) return <FullScreenLoader />;
  return <ConfigurationForm initial={initial} />;
}
