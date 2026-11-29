import { useEffect, useState } from "react";
import { Text } from "@mantine/core";

const isConfigRoute = () => window.location.hash.startsWith("#/config");

/**
 * package.json version pinned to the bottom center of every screen except
 * the #/config settings page, which shows it beside its title instead.
 */
export function AppVersion() {
  const [hidden, setHidden] = useState(isConfigRoute);

  useEffect(() => {
    const update = () => setHidden(isConfigRoute());
    window.addEventListener("hashchange", update);
    return () => window.removeEventListener("hashchange", update);
  }, []);

  if (hidden) return null;

  return (
    <Text
      size="xs"
      c="dimmed"
      pos="fixed"
      bottom={4}
      left="50%"
      style={{ transform: "translateX(-50%)", pointerEvents: "none", zIndex: 1000 }}
    >
      v{__APP_VERSION__}
    </Text>
  );
}
