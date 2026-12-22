import { Component, type ErrorInfo, type ReactNode } from 'react';
import { AlertTriangle, RefreshCw } from 'lucide-react';

interface ErrorBoundaryProps {
  children: ReactNode;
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

    return (
      <div className="fatal-error-screen" role="alert">
        <div className="fatal-error-card">
          <div className="fatal-error-icon">
            <AlertTriangle size={24} />
          </div>
          <h1>页面渲染遇到异常</h1>
          <p>
            当前视图未能正常加载。你可以刷新页面重试，本地已保存的协同数据不会丢失。
          </p>
          <pre className="fatal-error-detail">{this.state.errorMessage}</pre>
          <div className="fatal-error-actions">
            <button
              type="button"
              className="btn btn-primary"
              onClick={() => window.location.reload()}
            >
              <RefreshCw size={14} /> 刷新页面重试
            </button>
            <button
              type="button"
              className="btn btn-ghost"
              onClick={() => this.setState({ hasError: false, errorMessage: '' })}
            >
              尝试恢复视图
            </button>
          </div>
        </div>
      </div>
    );
  }
}
