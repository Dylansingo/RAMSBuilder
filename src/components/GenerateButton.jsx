import React from 'react';

export default function GenerateButton({ onClick, disabled, generating }) {
  return (
    <div className="generate-section">
      <button
        type="button"
        className="btn-primary"
        onClick={onClick}
        disabled={disabled}
      >
        {generating ? 'Generating...' : 'Generate RAMS Pack'}
      </button>
    </div>
  );
}
