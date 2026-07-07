import React, { useEffect, useState } from "react";
import { FluentProvider } from "@fluentui/react-components";
import { ChatPanel } from "./components/ChatPanel";
import { SettingsPanel } from "./components/SettingsPanel";
import { bnpLightTheme } from "./theme";
import { loadPolicy, type OrgPolicy } from "./policy";
import { DEFAULT_APP_NAME } from "./config";

export function App() {
  const [showSettings, setShowSettings] = useState(false);
  const [appName, setAppName] = useState(DEFAULT_APP_NAME);
  // Loaded once and threaded down to ChatPanel/RulesPanel so every live AI
  // call resolves effective settings via `resolveSettings(policy)` — an
  // imposed/locked org value must win over a stored user override
  // regardless of whether Settings was ever opened. See CLAUDE.md B6/B7.
  const [policy, setPolicy] = useState<OrgPolicy>({});

  useEffect(() => {
    void loadPolicy().then(orgPolicy => {
      setPolicy(orgPolicy);
      const name = orgPolicy.appName ?? DEFAULT_APP_NAME;
      setAppName(name);
      document.title = name;
    });
  }, []);

  return (
    <FluentProvider theme={bnpLightTheme}>
      {showSettings ? (
        <SettingsPanel
          onSave={() => setShowSettings(false)}
          onClose={() => setShowSettings(false)}
        />
      ) : (
        <ChatPanel appName={appName} onSettings={() => setShowSettings(true)} policy={policy} />
      )}
    </FluentProvider>
  );
}
