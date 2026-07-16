import React from 'react'
import { StrictMode } from 'react'
import { createRoot } from 'react-dom/client'
import './index.css'
import App from './App.jsx'

class ErrorBoundary extends React.Component {
  constructor(props) {
    super(props);
    this.state = { hasError: false, error: null };
  }

  static getDerivedStateFromError(error) {
    return { hasError: true, error };
  }

  componentDidCatch(error, errorInfo) {
    console.error("ErrorBoundary caught an error", error, errorInfo);
  }

  render() {
    if (this.state.hasError) {
      return (
        <div style={{ padding: '40px', maxWidth: '800px', margin: '100px auto', backgroundColor: '#fff5f5', border: '1px solid #feb2b2', borderRadius: '12px', fontFamily: 'sans-serif' }}>
          <h2 style={{ color: '#c53030', marginBottom: '16px' }}>系统运行时崩溃 (Crash Detected)</h2>
          <p style={{ fontSize: '14px', color: '#742a2a', fontWeight: '600' }}>
            错误信息: {this.state.error && this.state.error.toString()}
          </p>
          <div style={{ marginTop: '20px', fontSize: '12px', color: '#9b2c2c', backgroundColor: '#fff', padding: '15px', borderRadius: '8px', border: '1px solid #fed7d7', whiteSpace: 'pre-wrap', maxHeight: '400px', overflowY: 'auto' }}>
            {this.state.error && this.state.error.stack}
          </div>
          <button 
            onClick={() => { localStorage.clear(); sessionStorage.clear(); window.location.reload(); }}
            style={{ marginTop: '20px', padding: '10px 20px', backgroundColor: '#c53030', color: '#fff', border: 'none', borderRadius: '6px', cursor: 'pointer', fontWeight: '600' }}
          >
            一键清除本地数据并刷新系统
          </button>
        </div>
      );
    }

    return this.props.children;
  }
}

createRoot(document.getElementById('root')).render(
  <StrictMode>
    <ErrorBoundary>
      <App />
    </ErrorBoundary>
  </StrictMode>,
)
