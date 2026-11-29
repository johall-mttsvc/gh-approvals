import { useState, type FormEvent } from "react";
import type { Choices, Chosen, TrayConnection } from "@cmdless/gh-approvals-protocol/browser";
import { Alert, Button, Group, Select, Stack, TextInput } from "@mantine/core";

const describe = (error: unknown) => (error instanceof Error ? error.message : String(error));

const firstOfEach = (choices: Choices): Chosen =>
  Object.fromEntries(Object.entries(choices).map(([name, options]) => [name, options[0] ?? ""]));

/** Ask the connected tray what can be done with a GitHub URL, then submit the chosen options. */
export function ApprovalForm({ connection }: { connection: TrayConnection }) {
  const [url, setUrl] = useState("");
  const [choices, setChoices] = useState<{ url: string; choices: Choices }>();
  const [chosen, setChosen] = useState<Chosen>({});
  const [busy, setBusy] = useState<"choices" | "submit">();
  const [error, setError] = useState<string>();
  const [done, setDone] = useState<string>();

  async function requestChoices(e: FormEvent) {
    e.preventDefault();
    const target = url.trim();
    if (!target) return;
    setBusy("choices");
    setError(undefined);
    setDone(undefined);
    setChoices(undefined);
    try {
      const result = await connection.choices(target);
      setChoices({ url: target, choices: result });
      setChosen(firstOfEach(result));
    } catch (err) {
      setError(describe(err));
    } finally {
      setBusy(undefined);
    }
  }

  async function submit() {
    if (!choices) return;
    setBusy("submit");
    setError(undefined);
    try {
      await connection.submit(choices.url, chosen);
      setDone(`Sent ${Object.values(chosen).join(" / ")} for ${choices.url}`);
      setChoices(undefined);
      setUrl("");
    } catch (err) {
      setError(describe(err));
    } finally {
      setBusy(undefined);
    }
  }

  return (
    <Stack gap="md" maw={640}>
      <form onSubmit={requestChoices}>
        <Group gap="xs" align="flex-end" wrap="nowrap">
          <TextInput
            label="Pull request or workflow run URL"
            placeholder="https://github.com/owner/repo/pull/123"
            value={url}
            onChange={(e) => {
              setUrl(e.currentTarget.value);
              setChoices(undefined);
            }}
            disabled={!!busy}
            style={{ flex: 1 }}
          />
          <Button type="submit" loading={busy === "choices"} disabled={!!busy || !url.trim()}>
            Get choices
          </Button>
        </Group>
      </form>

      {error && (
        <Alert color="red" title="Couldn't do that">
          {error}
        </Alert>
      )}
      {done && <Alert color="green">{done}</Alert>}

      {choices && (
        <Stack gap="sm">
          {Object.entries(choices.choices).map(([name, options]) => (
            <Select
              key={name}
              label={name.charAt(0).toUpperCase() + name.slice(1)}
              data={options}
              value={chosen[name] ?? null}
              onChange={(value) => value && setChosen((c) => ({ ...c, [name]: value }))}
              allowDeselect={false}
              disabled={!!busy}
            />
          ))}
          <Group>
            <Button onClick={submit} loading={busy === "submit"} disabled={!!busy}>
              Submit
            </Button>
          </Group>
        </Stack>
      )}
    </Stack>
  );
}
