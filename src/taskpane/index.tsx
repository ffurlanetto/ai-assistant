import React from 'react';
import { createRoot } from 'react-dom/client';
import { app } from '@microsoft/teams-js';
import { App } from './App';

let rendered = false;

function renderApp() {
  if (rendered) return;
  rendered = true;
  const container = document.getElementById('container') ?? document.body;
  createRoot(container).render(<App />);
}

// The Outlook app-bar personal tab (staticTabs) hosts this page like a Teams
// personal tab and only signals readiness via the Teams JS SDK — Office.onReady
// never fires there. The ribbon-launched task pane is a classic Office.js host
// and only fires Office.onReady. Race both so either host can render the app.
Office.onReady(renderApp);
app.initialize().then(renderApp).catch(() => {
  // Not hosted inside a Teams-style frame (e.g. plain browser tab) — Office.onReady
  // above will render the app instead.
});
