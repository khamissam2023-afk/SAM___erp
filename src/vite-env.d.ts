/// <reference types="vite/client" />
/// <reference types="vite-plugin-pwa/client" />

interface Window {
  samErpDesktop?: {
    platform: string;
    runtime: string;
    isDesktopApp?: boolean;
  };
}
