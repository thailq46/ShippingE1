import {StrictMode} from 'react';
import {createRoot} from 'react-dom/client';
import './styles/tokens.css';
import './styles/layout.css';
import './styles/global.css';
import './styles/dashboard.css';
import './styles/delivery.css';
import './styles/delivery-note-paper.css';
import './styles/excel-toolbar.css';
import './styles/template-manager.css';
import App from './App.jsx';

createRoot(document.getElementById('root')).render(
  <StrictMode>
    <App />
  </StrictMode>,
);
