import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import { registerSW } from 'virtual:pwa-register';
import App from './App.tsx';
import { ErrorBoundary } from './components/ErrorBoundary.tsx';
import './index.css';

// Register Service Worker for Hybrid Desktop offline launch & auto-updates
try {
  registerSW({
    immediate: true,
    onOfflineReady() {
      window.dispatchEvent(new CustomEvent('sam-erp-offline-ready'));
    },
    onNeedRefresh() {
      window.dispatchEvent(new CustomEvent('sam-erp-update-available'));
    },
  });
} catch {
  // Ignore SW registration failures in unsupported contexts
}

createRoot(document.getElementById('root')!).render(
  <StrictMode>
    <ErrorBoundary>
      <App />
    </ErrorBoundary>
  </StrictMode>,
);
