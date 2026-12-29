import { Component, type ErrorInfo, type ReactNode } from 'react';
import { AlertTriangle, RefreshCw } from 'lucide-react';

interface ErrorBoundaryProps {
  children: ReactNode;
  /** Compact inline mode for scoped editor panes / drawers so outer navigation stays usable */
  inline?: boolean;
  title?: string;
  onReset?: () => void;
}

interface ErrorBoundaryState {
  hasError: boolean;
  errorMessage: string;
}

export class ErrorBoundary extends Component<ErrorBoundaryProps, ErrorBoundaryState> {
  state: ErrorBoundaryState = {
    hasError: false,
    errorMessage: '',
  };

  static getDerivedStateFromError(error: Error): ErrorBoundaryState {
    return {
      hasError: true,
      errorMessage: error?.message || '发生未知运行时异常',
    };
  }

  componentDidCatch(error: Error, info: ErrorInfo): void {
    console.error('[ErrorBoundary] Uncaught UI error:', error, info.componentStack);
  }

  render(): ReactNode {
    if (!this.state.hasError) {
      return this.props.children;
    }

    const handleReset = () => {
      this.setState({ hasError: false, errorMessage: '' });
      this.props.onReset?.();
    };

    return (
      <div
        className={this.props.inline ? 'fatal-error-screen inline-error-screen' : 'fatal-error-screen'}
        role="alert"
      >
        <div className="fatal-error-card">
          <div className="fatal-error-icon">
            <AlertTriangle size={24} />
          </div>
          <h1>{this.props.title || '页面渲染遇到异常'}</h1>
          <p>
            当前视图未能正常加载。你可以尝试恢复视图或刷新页面，本地已保存的协同数据不会丢失。
          </p>
          <pre className="fatal-error-detail">{this.state.errorMessage}</pre>
          <div className="fatal-error-actions">
            <button type="button" className="btn btn-primary" onClick={handleReset}>
              <RefreshCw size={14} /> 尝试恢复视图
            </button>
            <button
              type="button"
              className="btn btn-ghost"
              onClick={() => window.location.reload()}
            >
              刷新页面
            </button>
          </div>
        </div>
      </div>
    );
  }
}
