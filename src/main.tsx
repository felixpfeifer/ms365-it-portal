import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import { BrowserRouter } from 'react-router-dom';
import App from './App';
import { configureAuth } from './auth/msal';
import { loadPortal } from './config/portal';
import './styles.css';

const root = createRoot(document.getElementById('root')!);
void loadPortal()
  .then(() => {
    configureAuth();
    root.render(
      <StrictMode>
        <BrowserRouter>
          <App />
        </BrowserRouter>
      </StrictMode>,
    );
  })
  .catch(() => root.render(<p role="alert">Unable to load the portal configuration. Reload the page to retry.</p>));
