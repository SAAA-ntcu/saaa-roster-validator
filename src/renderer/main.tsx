import React from 'react';
import ReactDOM from 'react-dom/client';
import { installBrowserApiIfNeeded } from './browserApi';
import App from './App';
import './index.css';

installBrowserApiIfNeeded();

ReactDOM.createRoot(document.getElementById('root')!).render(
  <React.StrictMode>
    <App />
  </React.StrictMode>
);
