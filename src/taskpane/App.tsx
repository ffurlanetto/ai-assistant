import React, { useState } from 'react';
import { FluentProvider, webLightTheme } from '@fluentui/react-components';
import { TabBar, TabId } from './components/TabBar';
import { SummarizeTab } from './components/SummarizeTab';
import { DraftTab } from './components/DraftTab';
import { SortTab } from './components/SortTab';
import { CategoriesTab } from './components/CategoriesTab';
import { SettingsPanel } from './components/SettingsPanel';

export function App() {
  const [activeTab, setActiveTab] = useState<TabId>('summarize');
  const [showSettings, setShowSettings] = useState(false);

  const handleNeedSettings = () => setShowSettings(true);

  return (
    <FluentProvider theme={webLightTheme}>
      <TabBar
        activeTab={activeTab}
        onTabChange={setActiveTab}
        onSettings={() => setShowSettings(true)}
      />
      <div style={{ flex: 1, overflow: 'auto' }}>
        {showSettings ? (
          <SettingsPanel
            onSave={() => setShowSettings(false)}
            onClose={() => setShowSettings(false)}
          />
        ) : (
          <>
            {activeTab === 'summarize' && <SummarizeTab onNeedSettings={handleNeedSettings} />}
            {activeTab === 'draft' && <DraftTab onNeedSettings={handleNeedSettings} />}
            {activeTab === 'sort' && <SortTab onNeedSettings={handleNeedSettings} />}
            {activeTab === 'categories' && <CategoriesTab onNeedSettings={handleNeedSettings} />}
          </>
        )}
      </div>
    </FluentProvider>
  );
}
