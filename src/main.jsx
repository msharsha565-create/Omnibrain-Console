import React from 'react';
import { createRoot } from 'react-dom/client';
import OmniBrainConsole from './OmniBrainConsole.jsx';
import './index.css';

createRoot(document.getElementById('root')).render(
  <React.StrictMode>
    <OmniBrainConsole />
  </React.StrictMode>
);
