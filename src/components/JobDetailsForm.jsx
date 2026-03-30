import React from 'react';

export default function JobDetailsForm({ jobDetails, onChange }) {
  function handleChange(field, value) {
    onChange({ ...jobDetails, [field]: value });
  }

  return (
    <section className="card">
      <h2>Job Details</h2>
      <div className="form-grid">
        <div className="form-field">
          <label htmlFor="jobNumber">Job Number *</label>
          <input
            id="jobNumber"
            type="text"
            value={jobDetails.jobNumber}
            onChange={(e) => handleChange('jobNumber', e.target.value)}
            placeholder="e.g. 4821"
          />
        </div>
        <div className="form-field">
          <label htmlFor="siteName">Site Name *</label>
          <input
            id="siteName"
            type="text"
            value={jobDetails.siteName}
            onChange={(e) => handleChange('siteName', e.target.value)}
            placeholder="e.g. Example School"
          />
        </div>
        <div className="form-field">
          <label htmlFor="client">Client *</label>
          <input
            id="client"
            type="text"
            value={jobDetails.client}
            onChange={(e) => handleChange('client', e.target.value)}
            placeholder="e.g. Example Client Ltd"
          />
        </div>
        <div className="form-field">
          <label htmlFor="workDate">Work Date *</label>
          <input
            id="workDate"
            type="date"
            value={jobDetails.workDate}
            onChange={(e) => handleChange('workDate', e.target.value)}
          />
        </div>
      </div>
    </section>
  );
}
