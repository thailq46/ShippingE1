import '@fontsource/inter/latin-400.css';
import '@fontsource/inter/latin-500.css';
import '@fontsource/inter/latin-600.css';
import '@fontsource/inter/latin-700.css';
import '@fontsource/inter/latin-800.css';
import '@fontsource/inter/latin-ext-400.css';
import '@fontsource/inter/latin-ext-500.css';
import '@fontsource/inter/latin-ext-600.css';
import '@fontsource/inter/latin-ext-700.css';
import '@fontsource/inter/latin-ext-800.css';
import '@fontsource/inter/vietnamese-400.css';
import '@fontsource/inter/vietnamese-500.css';
import '@fontsource/inter/vietnamese-600.css';
import '@fontsource/inter/vietnamese-700.css';
import '@fontsource/inter/vietnamese-800.css';
import '@fontsource/jetbrains-mono/latin-400.css';
import '@fontsource/jetbrains-mono/latin-500.css';
import '@fontsource/jetbrains-mono/latin-600.css';
import '@fontsource/jetbrains-mono/latin-700.css';
import '@fontsource/jetbrains-mono/latin-ext-400.css';
import '@fontsource/jetbrains-mono/latin-ext-500.css';
import '@fontsource/jetbrains-mono/latin-ext-600.css';
import '@fontsource/jetbrains-mono/latin-ext-700.css';
import '@fontsource/jetbrains-mono/vietnamese-400.css';
import '@fontsource/jetbrains-mono/vietnamese-500.css';
import '@fontsource/jetbrains-mono/vietnamese-600.css';
import '@fontsource/jetbrains-mono/vietnamese-700.css';
import {StrictMode} from 'react';
import {createRoot} from 'react-dom/client';
import App from './App.jsx';
import {ConfirmProvider} from './components/common/ConfirmDialog.jsx';
import {NotificationProvider} from './components/common/Notification.jsx';
import './styles/auth.css';
import './styles/confirm-dialog.css';
import './styles/dashboard.css';
import './styles/date-time-picker.css';
import './styles/delivery-note-paper.css';
import './styles/delivery.css';
import './styles/excel-toolbar.css';
import './styles/global.css';
import './styles/layout.css';
import './styles/notification.css';
import './styles/order-packing.css';
import './styles/template-manager.css';
import './styles/tokens.css';

createRoot(document.getElementById('root')).render(
  <StrictMode>
    <NotificationProvider defaultPlacement="topRight">
      <ConfirmProvider>
        <App />
      </ConfirmProvider>
    </NotificationProvider>
  </StrictMode>,
);
