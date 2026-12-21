import React, { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import './index.css';
import App from './App.jsx';

class ErrorBoundary extends React.Component {
  constructor(props) {
    super(props);
    this.state = { hasError: false, message: '' };
  }

  static getDerivedStateFromError(error) {
    return { hasError: true, message: error?.message || 'Error inesperado al mostrar el informe.' };
  }

  componentDidCatch(error, info) {
    console.error('ErrorBoundary caught:', error, info);
  }

  render() {
    if (this.state.hasError) {
      return (
        <div style={{ maxWidth: 480, margin: '3rem auto', padding: '1.5rem', background: '#fff', borderRadius: 12, border: '1px solid #dce4ec', textAlign: 'center', fontFamily: 'system-ui, sans-serif', color: '#093947' }}>
          <h2 style={{ marginBottom: '0.75rem' }}>No se pudo mostrar el informe</h2>
          <p style={{ fontSize: '0.9rem', color: '#4e6772', marginBottom: '1rem' }}>{this.state.message}</p>
          <button
            onClick={() => window.location.reload()}
            style={{ background: '#7B1C55', color: '#fff', border: 'none', borderRadius: 8, padding: '0.6rem 1.2rem', fontWeight: 700, cursor: 'pointer' }}
          >
            Recargar página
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
  </StrictMode>
);
