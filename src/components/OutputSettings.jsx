import React from 'react';

export default function OutputSettings({ outputFolder, onFolderChange, outputFilename }) {
  async function handleBrowse() {
    if (!window.electronAPI) {
      alert('Folder picker is only available inside the Electron app. Run: npm run electron:dev');
      return;
    }
    const folder = await window.electronAPI.selectOutputFolder();
    if (folder) {
      onFolderChange(folder);
    }
  }

  return (
    <section className="card">
      <h2>Output</h2>
      <div className="output-row">
        <div className="form-field output-folder-field">
          <label>Save Location *</label>
          <div className="folder-picker">
            <input
              type="text"
              value={outputFolder}
              readOnly
              placeholder="Choose a folder..."
              className="folder-input"
            />
            <button type="button" className="btn-secondary" onClick={handleBrowse}>
              Browse...
            </button>
          </div>
        </div>
      </div>
      {outputFilename && (
        <p className="output-preview">
          Output file: <strong>{outputFilename}</strong>
        </p>
      )}
    </section>
  );
}
