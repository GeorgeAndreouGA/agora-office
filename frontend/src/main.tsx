import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import '@fontsource/cinzel/500.css';
import '@fontsource/cinzel/700.css';
import '@fontsource/alegreya-sans/400.css';
import '@fontsource/alegreya-sans/500.css';
import '@fontsource/alegreya-sans/700.css';
import '@fontsource/gfs-didot/greek-400.css';
import './styles/greek.css';
import { App } from './App';
import { ToastProvider } from './lib/toast';
import { trackViewport } from './lib/mobile';

// Phones: keep the app sized to what is visible above the on-screen keyboard.
trackViewport();

createRoot(document.getElementById('root')!).render(
  <StrictMode>
    <ToastProvider>
      <App />
    </ToastProvider>
  </StrictMode>,
);
