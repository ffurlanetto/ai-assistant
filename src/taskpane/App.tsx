import React, { useState } from "react";
import { FluentProvider } from "@fluentui/react-components";
import { ChatPanel } from "./components/ChatPanel";
import { SettingsPanel } from "./components/SettingsPanel";
import { bnpLightTheme } from "./theme";

export function App() {
  const [showSettings, setShowSettings] = useState(false);

  return (
    <FluentProvider theme={bnpLightTheme}>
      {showSettings ? (
        <SettingsPanel
          onSave={() => setShowSettings(false)}
          onClose={() => setShowSettings(false)}
        />
      ) : (
        <ChatPanel onSettings={() => setShowSettings(true)} />
      )}
    </FluentProvider>
  );
}
