import { useCallback, useEffect, useRef, useState } from "react";
import type { TrayConnection } from "@cmdless/gh-approvals-protocol/browser";

import { useTrayClient } from "./TrayClientProvider";

export type TrayConnectionState =
  | { status: "idle" }
  | { status: "connecting"; deviceId: string }
  | { status: "connected"; deviceId: string; connection: TrayConnection }
  | { status: "failed"; deviceId: string; error: string };

const describe = (error: unknown) => (error instanceof Error ? error.message : String(error));

/**
 * One connection to a tray at a time. Auto-connects when exactly one tray is
 * online, unless connecting to it already failed (then it waits for a click).
 */
export function useTrayConnection() {
  const { client, trays } = useTrayClient();
  const [state, setState] = useState<TrayConnectionState>({ status: "idle" });
  // Bumped per attempt so late results from a superseded attempt are ignored.
  const attempt = useRef(0);
  const current = useRef<TrayConnection>(undefined);
  const failed = useRef(new Set<string>());

  const disconnect = useCallback(() => {
    attempt.current++;
    current.current?.close();
    current.current = undefined;
    setState({ status: "idle" });
  }, []);

  const connect = useCallback(
    (deviceId: string) => {
      const id = ++attempt.current;
      current.current?.close();
      current.current = undefined;
      setState({ status: "connecting", deviceId });

      client.connect(deviceId).then(
        (connection) => {
          if (id !== attempt.current) return connection.close();
          failed.current.delete(deviceId);
          current.current = connection;
          connection.onClose(() => {
            if (current.current !== connection) return;
            current.current = undefined;
            setState({ status: "failed", deviceId, error: "The connection closed." });
          });
          setState({ status: "connected", deviceId, connection });
        },
        (error) => {
          if (id !== attempt.current) return;
          failed.current.add(deviceId);
          setState({ status: "failed", deviceId, error: describe(error) });
        }
      );
    },
    [client]
  );

  // Auto-connect to the sole tray.
  const sole = trays.length === 1 ? trays[0].deviceId : undefined;
  useEffect(() => {
    if (state.status === "idle" && sole && !failed.current.has(sole)) connect(sole);
  }, [state.status, sole, connect]);

  // Close the connection when leaving.
  useEffect(
    () => () => {
      attempt.current++;
      current.current?.close();
    },
    []
  );

  return { state, connect, disconnect };
}
