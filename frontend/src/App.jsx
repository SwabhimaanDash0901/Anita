import React, { useRef, useState } from 'react';

const API_URL = import.meta.env.VITE_API_URL || 'http://localhost:8080';

function Icon({ name }) {
  const paths = {
    home: <><path d="m3 10 9-7 9 7"/><path d="M5 9v11h14V9M9 20v-7h6v7"/></>,
    folder: <><path d="M3 6.5A1.5 1.5 0 0 1 4.5 5H10l2 2h7.5A1.5 1.5 0 0 1 21 8.5v9a1.5 1.5 0 0 1-1.5 1.5h-15A1.5 1.5 0 0 1 3 17.5z"/></>,
    activity: <><path d="M3 12h4l3-8 4 16 3-8h4"/></>,
    upload: <><path d="M12 16V4m0 0L7.5 8.5M12 4l4.5 4.5"/><path d="M5 14v5a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1v-5"/></>,
    check: <path d="m5 12 4 4L19 6"/>,
    arrow: <><path d="M5 12h14"/><path d="m13 6 6 6-6 6"/></>,
    file: <><path d="M13 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V10z"/><path d="M13 3v7h7M8 15h8M8 18h6"/></>,
  };
  return <svg className="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">{paths[name]}</svg>;
}

export default function App() {
  const inputRef = useRef(null);
  const [file, setFile] = useState(null);
  const [busy, setBusy] = useState(false);
  const [message, setMessage] = useState('');
  const [dragging, setDragging] = useState(false);

  function chooseFile(nextFile) {
    setMessage('');
    if (!nextFile) return;
    if (!/\.(xlsx|xls)$/i.test(nextFile.name)) {
      setFile(null);
      setMessage('Please choose an Excel workbook ending in .xlsx or .xls.');
      return;
    }
    setFile(nextFile);
  }

  async function processFile() {
    if (!file) return;
    setBusy(true);
    setMessage('Uploading and preparing your workbook…');
    try {
      const body = new FormData();
      body.append('file', file);
      const response = await fetch(`${API_URL}/api/files/process`, { method: 'POST', body });
      if (!response.ok) throw new Error(response.status === 400 ? 'The file could not be read. Check that it is a valid Excel workbook.' : 'The server could not process this workbook.');
      const blob = await response.blob();
      const disposition = response.headers.get('Content-Disposition') || '';
      const filename = disposition.match(/filename="?([^";]+)"?/i)?.[1] || `${file.name.replace(/\.(xlsx|xls)$/i, '')}-processed.xlsx`;
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = filename;
      link.click();
      URL.revokeObjectURL(url);
      setMessage('Workbook prepared and downloaded. Next up: review the changes.');
    } catch (error) {
      setMessage(error.message || 'Could not connect to the local API. Make sure Spring Boot is running on port 8080.');
    } finally {
      setBusy(false);
    }
  }

  return <div className="app-shell">
    <aside className="sidebar">
      <a className="brand" href="#home" aria-label="Anita Work Assistant home"><span className="brand-mark">A</span><span className="brand-name">anita<span className="brand-period">.</span><small>PMO WORKSPACE</small></span></a>
      <div className="nav-label">WORKSPACE</div>
      <nav className="side-nav" aria-label="Main navigation">
        <a className="nav-item active" href="#home"><Icon name="home"/>Overview</a>
        <a className="nav-item disabled" href="#projects" onClick={e => e.preventDefault()}><Icon name="folder"/>Projects <span className="soon-tag">SOON</span></a>
        <a className="nav-item disabled" href="#activity" onClick={e => e.preventDefault()}><Icon name="activity"/>Activity <span className="soon-tag">SOON</span></a>
      </nav>
      <div className="sidebar-bottom"><span className="sidebar-orbit">✳</span><p>One calm place<br/>for the moving parts.</p><span className="sidebar-version">LOCAL WORKSPACE · v0.1</span></div>
    </aside>

    <main className="main-area" id="home">
      <header className="topbar"><div className="breadcrumb">Workspace <span>/</span> Overview</div><div className="profile"><span className="online-dot"/>LOCAL MODE<span className="profile-avatar">A</span></div></header>
      <div className="content-wrap">
        <section className="welcome-row">
          <div className="welcome-copy"><div className="eyebrow"><span/> YOUR PMO, AT A GLANCE</div><h1>Good morning, Anita<span className="hello-comma">.</span></h1><p>Let’s turn that spreadsheet into a plan.</p></div>
          <div className="welcome-stamp" aria-hidden="true"><span>✳</span><small>KEEP<br/>IT<br/>MOVING</small></div>
        </section>

        <section className="dashboard-grid">
          <article className="upload-card">
            <div className="card-topline"><div><span className="step-label">YOUR NEXT ACTION</span><h2>Start with the latest export</h2></div><span className="card-index">01 <i>/ 03</i></span></div>
            <p className="upload-description">Upload Anita’s Excel file to prepare a clean workbook for review.</p>
            <div className={`dropzone ${dragging ? 'dragging' : ''} ${file ? 'has-file' : ''}`} onDragOver={e => { e.preventDefault(); setDragging(true); }} onDragLeave={() => setDragging(false)} onDrop={e => { e.preventDefault(); setDragging(false); chooseFile(e.dataTransfer.files[0]); }}>
              <input ref={inputRef} type="file" accept=".xlsx,.xls" onChange={e => chooseFile(e.target.files[0])} hidden />
              <div className="upload-icon-wrap"><Icon name={file ? 'file' : 'upload'}/></div>
              {file ? <><p className="drop-title">{file.name}</p><p className="drop-hint">{(file.size / 1024 / 1024).toFixed(2)} MB · <button className="text-button" onClick={() => { setFile(null); setMessage(''); }}>Remove file</button></p></> : <><p className="drop-title">Drop the workbook here</p><p className="drop-hint">or <button className="text-button" onClick={() => inputRef.current?.click()}>browse your files</button></p><span className="file-types">XLSX OR XLS <b>·</b> UP TO 20 MB</span></>}
            </div>
            <div className="upload-actions"><div className="privacy-note"><span className="privacy-lock">⌑</span><span>Stays on your local workspace.<br/>No email is sent at this step.</span></div><button className="primary-button" disabled={!file || busy} onClick={processFile}>{busy ? 'Preparing…' : 'Prepare workbook'}<Icon name="arrow"/></button></div>
            {message && <p className={`status-message ${message.startsWith('Workbook') ? 'success' : ''}`} role="status">{message}</p>}
          </article>

          <aside className="pulse-card">
            <div className="pulse-heading"><span className="step-label">THE WORKFLOW</span><span className="pulse-spark">✳</span></div>
            <h2>Small steps.<br/><em>Clear progress.</em></h2>
            <div className="workflow-list">
              <div className="workflow-step current"><span className="workflow-marker"><Icon name="upload"/></span><div><strong>Upload export</strong><small>Start with your workbook</small></div><span className="step-state">NOW</span></div>
              <div className="workflow-connector"/>
              <div className="workflow-step upcoming"><span className="workflow-marker"><Icon name="check"/></span><div><strong>Review changes</strong><small>Coming in the next step</small></div><span className="step-state">02</span></div>
              <div className="workflow-connector"/>
              <div className="workflow-step upcoming"><span className="workflow-marker"><Icon name="arrow"/></span><div><strong>Send the update</strong><small>Email workflow to follow</small></div><span className="step-state">03</span></div>
            </div>
            <div className="pulse-foot"><span className="tiny-leaf">✳</span> Made for fewer “quick status?” pings.</div>
          </aside>
        </section>

        <section className="bottom-row"><div className="tip-card"><span className="tip-asterisk">✳</span><div><span className="step-label">A LITTLE PMO WISDOM</span><p>“A spreadsheet is just a project plan wearing a disguise.”</p></div><span className="tip-attribution">— PROBABLY SOMEONE IN EXCEL</span></div><div className="local-note"><span className="local-note-dot"/>YOUR FILES STAY ON THIS DEVICE</div></section>
        <footer className="page-footer"><span>ANITA’S PMO WORKSPACE</span><span>KEEP THE CHAOS IN THE GANTT CHART <b>✳</b></span></footer>
      </div>
    </main>
  </div>;
}
