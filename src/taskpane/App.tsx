import React, { useEffect, useState } from "react";
import { FluentProvider } from "@fluentui/react-components";
import { ChatPanel } from "./components/ChatPanel";
import { SettingsPanel } from "./components/SettingsPanel";
import { bnpLightTheme } from "./theme";
import { loadAppName } from "./policy";
import { DEFAULT_APP_NAME } from "./config";

export function App() {
  const [showSettings, setShowSettings] = useState(false);
  const [appName, setAppName] = useState(DEFAULT_APP_NAME);

  useEffect(() => {
    void loadAppName().then(name => {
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
        <ChatPanel appName={appName} onSettings={() => setShowSettings(true)} />
      )}
    </FluentProvider>
  );
}
