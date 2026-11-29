import { useEffect, useState } from "react";
import { pages } from "@microsoft/teams-js";
import { Accordion, Code } from "@mantine/core";

import { useTeamsContext } from "../teams/TeamsContextProvider";

// Temporary: on-screen diagnostics for tab config persistence, since the
// browser console isn't reachable inside Teams.

const LAST_SAVE_KEY = "gh-approvals:lastConfigSave";

export interface SaveDiagnostic {
  at: string;
  sentContentUrl: string;
  setConfig: "resolved" | { error: string };
  readBack?: unknown;
}

export function recordSaveDiagnostic(entry: SaveDiagnostic) {
  try {
    localStorage.setItem(LAST_SAVE_KEY, JSON.stringify(entry));
  } catch {
    // storage blocked; diagnostics only
  }
}

function readSaveDiagnostic(): unknown {
  try {
    const raw = localStorage.getItem(LAST_SAVE_KEY);
    return raw ? JSON.parse(raw) : null;
  } catch {
    return "(localStorage unavailable)";
  }
}

export const describeError = (error: unknown) => (error instanceof Error ? error.message : String(error));

export function ConfigDiagnostics() {
  const { context } = useTeamsContext();
  const [getConfigResult, setGetConfigResult] = useState<unknown>("(loading)");

  useEffect(() => {
    pages
      .getConfig()
      .then(setGetConfigResult)
      .catch((error) => setGetConfigResult({ error: describeError(error) }));
  }, []);

  const info = {
    locationHref: window.location.href,
    frameContext: context.page.frameContext,
    pageId: context.page.id,
    hostClient: context.app.host.clientType,
    hostName: context.app.host.name,
    channelId: context.channel?.id,
    getConfigNow: getConfigResult,
    lastSave: readSaveDiagnostic(),
  };

  return (
    <Accordion variant="contained" w="100%" ta="left">
      <Accordion.Item value="diagnostics">
        <Accordion.Control>Diagnostics</Accordion.Control>
        <Accordion.Panel>
          <Code block style={{ whiteSpace: "pre-wrap", wordBreak: "break-all" }}>
            {JSON.stringify(info, null, 2)}
          </Code>
        </Accordion.Panel>
      </Accordion.Item>
    </Accordion>
  );
}
