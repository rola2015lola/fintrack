import React, { useState } from 'react'
import ReactDOM from 'react-dom/client'
import AppLight from './AppLight.jsx'
import AppDark from './AppDark.jsx'
import AppGenZ from './AppGenZ.jsx'

const THEMES = [
  { id: 'light', label: '☀️ Light & Clean',  Component: AppLight },
  { id: 'dark',  label: '🌙 Dark & Cool',    Component: AppDark  },
  { id: 'genz',  label: '🎨 Gen Z',          Component: AppGenZ  },
]

function Root() {
  const [theme, setTheme] = useState('light')
  const { Component } = THEMES.find(t => t.id === theme)

  return (
    <>
      {/* Theme switcher bar */}
      <div style={{
        position: 'fixed', top: 0, left: 0, right: 0, zIndex: 9999,
        background: '#111', padding: '8px 16px',
        display: 'flex', alignItems: 'center', gap: 8,
      }}>
        <span style={{ color: '#888', fontSize: 11, fontFamily: 'monospace', marginRight: 4 }}>TEMA:</span>
        {THEMES.map(t => (
          <button key={t.id} onClick={() => setTheme(t.id)} style={{
            padding: '4px 14px', borderRadius: 99, border: 'none', cursor: 'pointer',
            fontSize: 11, fontWeight: 700, fontFamily: 'monospace',
            background: theme === t.id ? '#CCFF57' : '#333',
            color: theme === t.id ? '#111' : '#aaa',
            transition: 'all 0.15s',
          }}>{t.label}</button>
        ))}
        <span style={{ marginLeft: 'auto', color: '#555', fontSize: 10, fontFamily: 'monospace' }}>
          ← usá esto para cambiar de tema antes de capturar en Figma
        </span>
      </div>
      {/* Offset for the bar */}
      <div style={{ paddingTop: 36 }}>
        <Component />
      </div>
    </>
  )
}

ReactDOM.createRoot(document.getElementById('root')).render(<Root />)
