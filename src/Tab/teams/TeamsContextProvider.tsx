import { createContext, useContext, useEffect, useState, type ReactNode } from "react";
import { app } from "@microsoft/teams-js";
import { useMantineColorScheme } from "@mantine/core";

import { FullScreenError, FullScreenLoader } from "../components/FullScreen";

export interface TeamsContextValue {
  context: app.Context;
}

const TeamsContext = createContext<TeamsContextValue | null>(null);

export function useTeamsContext(): TeamsContextValue {
  const value = useContext(TeamsContext);
  if (!value) throw new Error("useTeamsContext must be used inside <TeamsContextProvider>");
  return value;
}

// Outside a Teams host, app.initialize() can hang instead of rejecting.
const INIT_TIMEOUT_MS = 10_000;

function withTimeout<T>(promise: Promise<T>, ms: number): Promise<T> {
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => reject(new Error("Timed out connecting to Microsoft Teams.")), ms);
    promise.then(
      (v) => (clearTimeout(timer), resolve(v)),
      (e) => (clearTimeout(timer), reject(e))
    );
  });
}

// Teams themes are "default" (light), "dark" and "contrast".
const toColorScheme = (theme?: string) => (theme === "default" ? "light" : "dark");

type State = { status: "loading" } | { status: "error"; error: unknown } | { status: "ready"; value: TeamsContextValue };

export function TeamsContextProvider({ children }: { children: ReactNode }) {
  const [state, setState] = useState<State>({ status: "loading" });
  const { setColorScheme } = useMantineColorScheme();

  useEffect(() => {
    let cancelled = false;

    (async () => {
      try {
        await withTimeout(app.initialize(), INIT_TIMEOUT_MS);
        const context = await app.getContext();
        if (cancelled) return;

        setColorScheme(toColorScheme(context.app.theme));
        app.registerOnThemeChangeHandler((theme) => setColorScheme(toColorScheme(theme)));
        setState({ status: "ready", value: { context } });
      } catch (error) {
        if (!cancelled) setState({ status: "error", error });
      }
    })();

    return () => {
      cancelled = true;
    };
  }, [setColorScheme]);

  if (state.status === "loading") return <FullScreenLoader label="Connecting to Teams…" />;
  if (state.status === "error") {
    return (
      <FullScreenError
        title="Couldn't connect to Microsoft Teams"
        error="This app only works as a tab inside a Teams channel. Open it from Teams and try again."
      />
    );
  }

  return <TeamsContext.Provider value={state.value}>{children}</TeamsContext.Provider>;
}
