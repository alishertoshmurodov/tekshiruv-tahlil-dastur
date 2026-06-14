'use client'

import React from 'react'
import { SaveButton, useDocumentInfo } from '@payloadcms/ui'

const buttonStyle: React.CSSProperties = {
  padding: '0 16px',
  height: '38px',
  background: 'var(--theme-elevation-100)',
  border: '1px solid var(--theme-elevation-300)',
  borderRadius: '4px',
  cursor: 'pointer',
  color: 'var(--theme-text)',
  fontSize: '14px',
  fontWeight: 500,
  whiteSpace: 'nowrap',
}

export default function ExampleFormEditActions() {
  const { id } = useDocumentInfo()

  const download = (format: 'docx' | 'xlsx') => {
    window.location.href = `/api/example-forms/${id}/download${format === 'xlsx' ? '-xlsx' : ''}`
  }

  return (
    <div style={{ display: 'flex', gap: '8px', alignItems: 'center' }}>
      {id && (
        <>
          <button type="button" onClick={() => download('xlsx')} style={buttonStyle}>
            Download Excel
          </button>
          <button type="button" onClick={() => download('docx')} style={buttonStyle}>
            Download DOCX
          </button>
        </>
      )}
      <SaveButton />
    </div>
  )
}
