import type { ReactNode } from "react";
import { Center, Loader, Stack, Text, Title } from "@mantine/core";

/** Fills the viewport and centers its children vertically and horizontally. */
export function FullScreen({ children }: { children: ReactNode }) {
  return (
    <Center mih="100dvh" p="md">
      <Stack align="center" gap="sm" maw={560} ta="center">
        {children}
      </Stack>
    </Center>
  );
}

export function FullScreenLoader({ label }: { label?: string }) {
  return (
    <FullScreen>
      <Loader />
      {label && <Text c="dimmed">{label}</Text>}
    </FullScreen>
  );
}

export function FullScreenError({ title = "Something went wrong", error }: { title?: string; error?: unknown }) {
  const message = error instanceof Error ? error.message : error ? String(error) : undefined;
  return (
    <FullScreen>
      <Title order={3} c="red">
        {title}
      </Title>
      {message && <Text c="dimmed">{message}</Text>}
    </FullScreen>
  );
}
