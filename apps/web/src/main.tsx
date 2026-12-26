import { Suspense, lazy } from 'react';
import { createRoot } from 'react-dom/client';
import { App } from './App';
import { ErrorBoundary } from './components/ErrorBoundary';
import './styles.css';
import './styles/excel-polish.css';
import './styles/word-polish.css';
import './styles/ppt-polish.css';
import './styles/pdf-polish.css';
import './styles/drive.css';

const StandalonePreviewPage = lazy(() =>
  import('./components/StandalonePreviewPage').then((m) => ({
    default: m.StandalonePreviewPage,
  })),
);

function isPreviewRoute(): boolean {
  const path = window.location.pathname.replace(/\/+$/, '');
  if (path === '/preview' || path.endsWith('/preview')) return true;
  const params = new URLSearchParams(window.location.search);
  return params.get('mode') === 'preview';
}

// Avoid React.StrictMode double mount/unmount cycles on heavy Canvas/WebWorker engines (Univer, PDF.js)
createRoot(document.getElementById('root')!).render(
  <ErrorBoundary>
    {isPreviewRoute() ? (
      <Suspense
        fallback={
          <div className="preview-center-state" style={{ height: '100vh' }}>
            <strong>正在启动文件在线预览…</strong>
          </div>
        }
      >
        <StandalonePreviewPage />
      </Suspense>
    ) : (
      <App />
    )}
  </ErrorBoundary>,
);
