import '@fontsource/be-vietnam-pro/400.css';
import '@fontsource/be-vietnam-pro/500.css';
import '@fontsource/be-vietnam-pro/600.css';
import '@fontsource/be-vietnam-pro/700.css';
import {StrictMode} from 'react';
import {createRoot} from 'react-dom/client';
import App from './App.jsx';
import './styles/auth.css';
import './styles/dashboard.css';
import './styles/delivery-note-paper.css';
import './styles/delivery.css';
import './styles/excel-toolbar.css';
import './styles/global.css';
import './styles/layout.css';
import './styles/order-packing.css';
import './styles/template-manager.css';
import './styles/tokens.css';

createRoot(document.getElementById('root')).render(
  <StrictMode>
    <App />
  </StrictMode>,
);
