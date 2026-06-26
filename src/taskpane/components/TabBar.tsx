import React from 'react';
import { Tab, TabList, Button, Tooltip } from '@fluentui/react-components';
import { Settings24Regular } from '@fluentui/react-icons';

export type TabId = 'summarize' | 'draft' | 'sort' | 'categories';

export interface TabBarProps {
  activeTab: TabId;
  onTabChange: (tab: TabId) => void;
  onSettings: () => void;
}

export function TabBar({ activeTab, onTabChange, onSettings }: TabBarProps) {
  return (
    <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', borderBottom: '1px solid #e0e0e0' }}>
      <TabList
        selectedValue={activeTab}
        onTabSelect={(_, d) => onTabChange(d.value as TabId)}
      >
        <Tab value="summarize">Summarize</Tab>
        <Tab value="draft">Draft</Tab>
        <Tab value="sort">Sort</Tab>
        <Tab value="categories">Categories</Tab>
      </TabList>
      <Tooltip content="Settings" relationship="label">
        <Button
          appearance="subtle"
          icon={<Settings24Regular />}
          onClick={onSettings}
          aria-label="Settings"
        />
      </Tooltip>
    </div>
  );
}
