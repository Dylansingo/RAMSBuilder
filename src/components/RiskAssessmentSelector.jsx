import React from 'react';

export default function RiskAssessmentSelector({ riskAssessments, selected, onChange }) {
  function toggleRA(id) {
    if (selected.includes(id)) {
      onChange(selected.filter((s) => s !== id));
    } else {
      onChange([...selected, id]);
    }
  }

  function selectAll() {
    onChange(riskAssessments.map((ra) => ra.id));
  }

  function clearAll() {
    onChange([]);
  }

  return (
    <section className="card">
      <div className="card-header-row">
        <h2>Risk Assessments</h2>
        <div className="bulk-actions">
          <button type="button" className="btn-link" onClick={selectAll}>
            Select All
          </button>
          <span className="divider">|</span>
          <button type="button" className="btn-link" onClick={clearAll}>
            Clear All
          </button>
        </div>
      </div>
      <p className="hint">
        Select the Risk Assessments relevant to this job. The Method Statement is always included.
      </p>
      <div className="checkbox-grid">
        {riskAssessments.map((ra) => (
          <label key={ra.id} className={`checkbox-item ${selected.includes(ra.id) ? 'checked' : ''}`}>
            <input
              type="checkbox"
              checked={selected.includes(ra.id)}
              onChange={() => toggleRA(ra.id)}
            />
            <span className="checkbox-label">{ra.displayName}</span>
          </label>
        ))}
      </div>
      <p className="selection-count">
        {selected.length} of {riskAssessments.length} selected
      </p>
    </section>
  );
}
