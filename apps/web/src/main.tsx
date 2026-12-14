import { createRoot } from 'react-dom/client';
import { App } from './App';
import './styles.css';

// Avoid React.StrictMode double mount/unmount cycles on heavy Canvas/WebWorker engines (Univer, PDF.js)
createRoot(document.getElementById('root')!).render(<App />);
