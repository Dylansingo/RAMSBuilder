import React, { useState, useEffect } from 'react';
import JobDetailsForm from './components/JobDetailsForm';
import RiskAssessmentSelector from './components/RiskAssessmentSelector';
import OutputSettings from './components/OutputSettings';
import GenerateButton from './components/GenerateButton';
import fallbackTemplates from './config/templates.json';

export default function App() {
  const [jobDetails, setJobDetails] = useState({
    siteName: '',
    jobNumber: '',
    client: '',
    workDate: '',
  });

  const [selectedRAs, setSelectedRAs] = useState([]);
  const [outputFolder, setOutputFolder] = useState('');
  const [status, setStatus] = useState({ type: '', message: '' });
  const [generating, setGenerating] = useState(false);
  const [riskAssessments, setRiskAssessments] = useState(fallbackTemplates.riskAssessments);

  useEffect(() => {
    let cancelled = false;
    (async () => {
      if (!window.electronAPI?.getTemplatesConfig) return;
      try {
        const cfg = await window.electronAPI.getTemplatesConfig();
        if (!cancelled && cfg?.riskAssessments?.length) {
          setRiskAssessments(cfg.riskAssessments);
        }
      } catch (e) {
        if (!cancelled) {
          setStatus({ type: 'error', message: `Could not load templates: ${e.message}` });
        }
      }
    })();
    return () => {
      cancelled = true;
    };
  }, []);

  useEffect(() => {
    if (window.electronAPI?.onProgress) {
      window.electronAPI.onProgress((message) => {
        setStatus({ type: 'info', message });
      });
      return () => {
        window.electronAPI.removeProgressListener?.();
      };
    }
  }, []);

  const outputFilename =
    jobDetails.jobNumber && jobDetails.siteName
      ? `${jobDetails.jobNumber} - ${jobDetails.siteName} - RAMS Pack.docx`
      : '';

  const canGenerate =
    jobDetails.siteName.trim() &&
    jobDetails.jobNumber.trim() &&
    jobDetails.client.trim() &&
    jobDetails.workDate &&
    outputFolder &&
    !generating;

  async function handleGenerate() {
    if (!canGenerate) return;
    setGenerating(true);
    setStatus({ type: 'info', message: 'Starting RAMS pack generation...' });

    try {
      const result = await window.electronAPI.generateRAMS({
        jobDetails,
        selectedRAs,
        outputFolder,
      });

      if (result.success) {
        setStatus({
          type: 'success',
          message: `RAMS pack saved successfully: ${result.outputPath}`,
        });
      } else {
        setStatus({ type: 'error', message: `Error: ${result.error}` });
      }
    } catch (err) {
      setStatus({ type: 'error', message: `Unexpected error: ${err.message}` });
    } finally {
      setGenerating(false);
    }
  }

  return (
    <div className="app">
      <header className="app-header">
        <h1>RAMS Document Builder</h1>
        <p className="subtitle">Generate site-specific RAMS packs</p>
      </header>

      <main className="app-main">
        <JobDetailsForm jobDetails={jobDetails} onChange={setJobDetails} />
        <RiskAssessmentSelector
          riskAssessments={riskAssessments}
          selected={selectedRAs}
          onChange={setSelectedRAs}
        />
        <OutputSettings
          outputFolder={outputFolder}
          onFolderChange={setOutputFolder}
          outputFilename={outputFilename}
        />
        <GenerateButton
          onClick={handleGenerate}
          disabled={!canGenerate}
          generating={generating}
        />

        {status.message && (
          <div className={`status-bar status-${status.type}`}>
            {status.message}
          </div>
        )}
      </main>
    </div>
  );
}
