import React, { useState } from "react";
import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import { ChatPanel } from "./components/ChatPanel";
import { SettingsPanel } from "./components/SettingsPanel";

export function App() {
  const [showSettings, setShowSettings] = useState(false);

  return (
    <FluentProvider theme={webLightTheme}>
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
