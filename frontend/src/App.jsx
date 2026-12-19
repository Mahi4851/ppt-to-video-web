import React, { useCallback, useEffect, useRef, useState } from 'react';
import {
  AlertCircle,
  Check,
  CheckCircle2,
  Copy,
  Download,
  FileArchive,
  Film,
  FolderOpen,
  Link2,
  Loader2,
  Moon,
  RefreshCw,
  Server,
  Settings,
  Sparkles,
  Sun,
  Upload,
  X,
} from 'lucide-react';
import {
  cancelJob,
  checkWorkerHealth,
  fetchJobStatus,
  formatBytes,
  formatDuration,
  getDefaultWorkerUrl,
  getSavedApiKey,
  normalizeBaseUrl,
  resolveWorkerUrl,
  saveWorkerConfig,
  uploadPptJob,
} from './api.js';
import { isFolderPickerSupported, saveSlidesToSelectedFolder } from './utils/folderExport.js';

const POLL_INTERVAL_MS = 1200;

function getInitialTheme() {
  if (typeof window === 'undefined') return 'dark';
  const saved = window.localStorage.getItem('slidemotion_theme');
  if (saved === 'light' || saved === 'dark') return saved;
  return window.matchMedia('(prefers-color-scheme: light)').matches ? 'light' : 'dark';
}

export default function App() {
  const [theme, setTheme] = useState(getInitialTheme);
  const [workerUrl, setWorkerUrl] = useState(getDefaultWorkerUrl);
  const [apiKey, setApiKey] = useState(getSavedApiKey);
  const [health, setHealth] = useState({ state: 'checking', data: null, error: '' });

  // Settings dialog state
  const dialogRef = useRef(null);
  const [draftUrl, setDraftUrl] = useState(workerUrl);
  const [draftKey, setDraftKey] = useState(apiKey);
  const [testingConnection, setTestingConnection] = useState(false);
  const [testResult, setTestResult] = useState(null);

  // Upload & options state
  const fileInputRef = useRef(null);
  const [file, setFile] = useState(null);
  const [isDragging, setIsDragging] = useState(false);
  const [minDuration, setMinDuration] = useState(10);
  const [resolution, setResolution] = useState(1080);
  const [fps, setFps] = useState(30);
  const [quality, setQuality] = useState(100);

  // Conversion job state
  const [uploading, setUploading] = useState(false);
  const [uploadProgress, setUploadProgress] = useState(0);
  const [job, setJob] = useState(null);
  const [error, setError] = useState('');

  // Export feedback state
  const [copiedId, setCopiedId] = useState('');
  const [folderSaving, setFolderSaving] = useState(false);
  const [folderStatus, setFolderStatus] = useState('');
  const [folderError, setFolderError] = useState('');

  const folderSupported = isFolderPickerSupported();

  // Apply theme
  useEffect(() => {
    document.documentElement.dataset.theme = theme;
    window.localStorage.setItem('slidemotion_theme', theme);
  }, [theme]);

  // Check worker health
  const refreshHealth = useCallback(async (urlToCheck = workerUrl) => {
    setHealth((prev) => ({ ...prev, state: 'checking', error: '' }));
    const controller = new AbortController();
    const timer = window.setTimeout(() => controller.abort(), 15000);
    try {
      const data = await checkWorkerHealth(urlToCheck, controller.signal);
      setHealth({ state: 'online', data, error: '' });
    } catch (err) {
      setHealth({
        state: 'offline',
        data: null,
        error: err.name === 'AbortError' ? 'Connection timed out' : err.message,
      });
    } finally {
      window.clearTimeout(timer);
    }
  }, [workerUrl]);

  useEffect(() => {
    refreshHealth(workerUrl);
  }, [workerUrl, refreshHealth]);

  // Poll active job status
  useEffect(() => {
    if (!job?.id) return undefined;
    if (!['queued', 'processing'].includes(job.status)) return undefined;

    let cancelled = false;
    let consecutiveErrors = 0;

    const poll = async () => {
      try {
        const updated = await fetchJobStatus(workerUrl, apiKey, job.id);
        consecutiveErrors = 0;
        if (!cancelled) {
          setJob(updated);
        }
      } catch (err) {
        if (cancelled) return;
        consecutiveErrors += 1;

        if (err.status === 404) {
          cancelled = true;
          window.clearInterval(interval);
          const msg =
            'The conversion server restarted or the job expired (common on free cloud tiers with large decks). Please try again or try 720p / fewer slides.';
          setError(msg);
          setJob((prev) =>
            prev
              ? { ...prev, status: 'failed', error: msg, message: 'Conversion interrupted.' }
              : prev
          );
          return;
        }

        if (consecutiveErrors >= 5) {
          cancelled = true;
          window.clearInterval(interval);
          setError(err.message);
          setJob((prev) =>
            prev
              ? { ...prev, status: 'failed', error: err.message, message: 'Lost connection to server.' }
              : prev
          );
        }
      }
    };

    const interval = window.setInterval(poll, POLL_INTERVAL_MS);
    return () => {
      cancelled = true;
      window.clearInterval(interval);
    };
  }, [job?.id, job?.status, workerUrl, apiKey]);

  const openSettings = () => {
    setDraftUrl(workerUrl);
    setDraftKey(apiKey);
    setTestResult(null);
    dialogRef.current?.showModal();
  };

  const closeSettings = () => {
    dialogRef.current?.close();
  };

  const handleTestConnection = async () => {
    const cleaned = normalizeBaseUrl(draftUrl);
    setTestingConnection(true);
    setTestResult(null);
    try {
      const data = await checkWorkerHealth(cleaned);
      setTestResult({
        ok: Boolean(data.engine_ready ?? data.powerpoint_available),
        text: data.engine === 'powerpoint' && data.engine_ready
          ? `Connected! PowerPoint ready (${data.powerpoint_version}) — animations preserved.`
          : data.engine === 'libreoffice' && data.engine_ready
          ? 'Connected! Cloud HD engine ready (static slide videos).'
          : `Server reachable, but no converter engine is ready: ${data.detail || 'Check backend setup'}`,
      });
    } catch (err) {
      setTestResult({ ok: false, text: err.message });
    } finally {
      setTestingConnection(false);
    }
  };

  const handleSaveSettings = (e) => {
    e.preventDefault();
    const saved = saveWorkerConfig(draftUrl, draftKey.trim());
    setWorkerUrl(saved || 'http://localhost:8000');
    setApiKey(draftKey.trim());
    closeSettings();
  };

  const handleSelectFile = (selectedFile) => {
    setError('');
    setFolderStatus('');
    setFolderError('');
    if (!selectedFile) return;
    const lower = selectedFile.name.toLowerCase();
    if (!lower.endsWith('.pptx') && !lower.endsWith('.ppt')) {
      setError('Please select a valid PowerPoint file (.pptx or .ppt).');
      return;
    }
    setFile(selectedFile);
  };

  const handleDrop = (e) => {
    e.preventDefault();
    setIsDragging(false);
    const dropped = e.dataTransfer?.files?.[0];
    if (dropped) {
      handleSelectFile(dropped);
    }
  };

  const handleStartConversion = async () => {
    if (!file) return;
    setError('');
    setFolderStatus('');
    setFolderError('');
    setUploading(true);
    setUploadProgress(0);
    setJob(null);

    try {
      const createdJob = await uploadPptJob({
        baseUrl: workerUrl,
        apiKey,
        file,
        options: {
          minDuration: Number(minDuration) || 10,
          resolution: Number(resolution) || 1080,
          fps: Number(fps) || 30,
          quality: Number(quality) || 100,
        },
        onUploadProgress: (pct) => setUploadProgress(pct),
      });
      setJob(createdJob);
    } catch (err) {
      setError(err.message);
    } finally {
      setUploading(false);
    }
  };

  const handleCancelJob = async () => {
    if (!job?.id) return;
    try {
      await cancelJob(workerUrl, apiKey, job.id);
      const updated = await fetchJobStatus(workerUrl, apiKey, job.id);
      setJob(updated);
    } catch (err) {
      setError(err.message);
    }
  };

  const handleReset = () => {
    setFile(null);
    setJob(null);
    setError('');
    setFolderStatus('');
    setFolderError('');
    setUploadProgress(0);
  };

  const resolveMediaUrl = useCallback(
    (url) => resolveWorkerUrl(workerUrl, url, apiKey),
    [workerUrl, apiKey]
  );

  const handleCopy = async (id, text) => {
    try {
      await navigator.clipboard.writeText(text);
      setCopiedId(id);
      window.setTimeout(() => setCopiedId(''), 1800);
    } catch {
      setError('Clipboard access was blocked by the browser.');
    }
  };

  const handleCopyAllLinks = async () => {
    if (!job?.slides?.length) return;
    const links = job.slides.map((s) => resolveMediaUrl(s.download_url || s.url)).join('\n');
    await handleCopy('all-links', links);
  };

  const handleSaveToFolder = async () => {
    if (!job?.slides?.length) return;
    setFolderError('');
    setFolderStatus('');
    setFolderSaving(true);
    try {
      const result = await saveSlidesToSelectedFolder({
        slides: job.slides,
        deckName: job.deck_name,
        apiKey,
        resolveUrl: resolveMediaUrl,
        onProgress: ({ current, total, filename, folderName }) => {
          setFolderStatus(`Saving ${filename} (${current}/${total}) to ${folderName}...`);
        },
      });
      setFolderStatus(`Saved all ${result.savedCount} video(s) to "${result.folderDisplay}".`);
    } catch (err) {
      if (err?.name === 'AbortError') {
        setFolderStatus('');
      } else {
        setFolderError(err.message);
      }
    } finally {
      setFolderSaving(false);
    }
  };

  const engineReady = Boolean(health.data?.engine_ready ?? health.data?.powerpoint_available);
  const animationsOn = Boolean(health.data?.animations_supported);

  const workerStatusInfo = (() => {
    if (health.state === 'checking') {
      return { cls: '', label: 'Connecting...' };
    }
    if (health.state === 'offline') {
      return { cls: 'offline', label: 'Server Offline' };
    }
    if (engineReady && animationsOn) {
      return { cls: 'online', label: 'PowerPoint Ready • Animations' };
    }
    if (engineReady) {
      return { cls: 'online', label: 'Cloud Engine Ready • HD' };
    }
    return { cls: 'warn', label: 'Server Online • Setup Needed' };
  })();

  const isBusy = uploading || job?.status === 'queued' || job?.status === 'processing';
  const resolvedZipUrl = job?.zip_url ? resolveMediaUrl(job.zip_url) : '';

  return (
    <div className="app-shell">
      <header className="topbar">
        <div className="brand">
          <div className="brand-mark" aria-hidden="true">
            <Film size={20} />
          </div>
          <div>
            <div className="brand-title">SlideMotion</div>
            <div className="brand-subtitle">PPT to HD Video Exporter</div>
          </div>
        </div>

        <div className="topbar-actions">
          <button
            type="button"
            className={`status-pill ${workerStatusInfo.cls}`}
            onClick={openSettings}
            title={health.error || health.data?.detail || 'Click to configure Windows worker URL'}
          >
            <span className="status-dot" aria-hidden="true" />
            <span>{workerStatusInfo.label}</span>
          </button>

          <button
            type="button"
            className="btn-icon"
            onClick={() => refreshHealth(workerUrl)}
            title="Recheck worker status"
            aria-label="Recheck worker status"
          >
            <RefreshCw size={16} className={health.state === 'checking' ? 'spin' : ''} />
          </button>

          <button
            type="button"
            className="btn-icon"
            onClick={openSettings}
            title="Worker settings"
            aria-label="Worker settings"
          >
            <Settings size={16} />
          </button>

          <button
            type="button"
            className="btn-icon"
            onClick={() => setTheme((prev) => (prev === 'dark' ? 'light' : 'dark'))}
            title="Toggle theme"
            aria-label="Toggle theme"
          >
            {theme === 'dark' ? <Sun size={16} /> : <Moon size={16} />}
          </button>
        </div>
      </header>

      <section className="hero">
        <div className="hero-badge">
          <Sparkles size={14} />
          <span>
            {engineReady && !animationsOn
              ? '100% Online • Cloud HD Engine (Static Slide Videos)'
              : 'Native PowerPoint Engine • Animations & Transitions Preserved'}
          </span>
        </div>
        <h1>Convert PowerPoint Slides into 10-Second Full HD Videos</h1>
        <p>
          Upload your <code>.pptx</code> deck right in the browser — no downloads or installs
          needed — then grab all videos as a ZIP, save straight to a folder, or copy individual
          download links.
        </p>
      </section>

      {health.state === 'offline' && (
        <div className="alert alert-warn" role="status">
          <AlertCircle size={18} style={{ flexShrink: 0, marginTop: 2 }} />
          <div>
            <strong>Conversion server is currently unreachable</strong> at{' '}
            <code>{workerUrl}</code>. If you just deployed on a free cloud tier (like Render), it
            may be waking up — click the refresh icon in 15–30 seconds. Site owners can update the
            server URL via the status badge above.
          </div>
        </div>
      )}

      {health.state === 'online' && !engineReady && (
        <div className="alert alert-warn" role="status">
          <AlertCircle size={18} style={{ flexShrink: 0, marginTop: 2 }} />
          <div>
            <strong>Converter engine not ready:</strong>{' '}
            {health.data?.detail || 'Install PowerPoint + pywin32 (Windows) or LibreOffice + FFmpeg (Linux).'}
          </div>
        </div>
      )}

      {health.state === 'online' && engineReady && !animationsOn && (
        <div className="alert alert-warn" role="status">
          <AlertCircle size={18} style={{ flexShrink: 0, marginTop: 2 }} />
          <div>
            <strong>Cloud Static HD Mode:</strong> Slides render online with zero installs as crisp
            1080p MP4 videos, but PowerPoint animations/transitions are flattened. For animated
            exports, connect this frontend to a Windows server with Microsoft PowerPoint.
          </div>
        </div>
      )}

      {/* Upload & Options Card */}
      <section className="card" aria-labelledby="upload-heading" style={{ marginTop: 20 }}>
        <div className="card-header">
          <h2 id="upload-heading" className="card-title">
            <Upload size={18} />
            1. Upload Presentation & Export Settings
          </h2>
          {job && !isBusy && (
            <button type="button" className="btn btn-secondary btn-sm" onClick={handleReset}>
              Convert Another Deck
            </button>
          )}
        </div>

        <input
          ref={fileInputRef}
          type="file"
          accept=".pptx,.ppt"
          hidden
          onChange={(e) => handleSelectFile(e.target.files?.[0])}
        />

        {!file ? (
          <div
            role="button"
            tabIndex={0}
            className={`dropzone ${isDragging ? 'dragging' : ''}`}
            onClick={() => fileInputRef.current?.click()}
            onKeyDown={(e) => {
              if (e.key === 'Enter' || e.key === ' ') {
                e.preventDefault();
                fileInputRef.current?.click();
              }
            }}
            onDragOver={(e) => {
              e.preventDefault();
              setIsDragging(true);
            }}
            onDragLeave={() => setIsDragging(false)}
            onDrop={handleDrop}
          >
            <div className="dropzone-icon">
              <Upload size={24} />
            </div>
            <div className="dropzone-title">Drop your .pptx file here, or click to browse</div>
            <div className="dropzone-hint">
              Supports PowerPoint (.pptx / .ppt)
              {health.data?.max_file_size_mb ? ` up to ${health.data.max_file_size_mb} MB` : ''}
            </div>
          </div>
        ) : (
          <div className="selected-file">
            <div className="selected-file-meta">
              <div className="file-icon-box">
                <Film size={20} />
              </div>
              <div style={{ minWidth: 0 }}>
                <div className="file-name" title={file.name}>
                  {file.name}
                </div>
                <div className="file-size">{formatBytes(file.size)}</div>
              </div>
            </div>
            <button
              type="button"
              className="btn btn-secondary btn-sm"
              onClick={() => fileInputRef.current?.click()}
              disabled={isBusy}
            >
              Change File
            </button>
          </div>
        )}

        <div className="options-grid">
          <div className="field">
            <label htmlFor="min-duration">Min Slide Duration (sec)</label>
            <input
              id="min-duration"
              type="number"
              min="1"
              max="300"
              step="1"
              value={minDuration}
              disabled={isBusy}
              onChange={(e) => setMinDuration(e.target.value)}
            />
          </div>

          <div className="field">
            <label htmlFor="resolution">Resolution</label>
            <select
              id="resolution"
              value={resolution}
              disabled={isBusy}
              onChange={(e) => setResolution(Number(e.target.value))}
            >
              <option value={720}>720p (HD)</option>
              <option value={1080}>1080p (Full HD)</option>
              <option value={2160}>2160p (4K)</option>
            </select>
          </div>

          <div className="field">
            <label htmlFor="fps">Frame Rate</label>
            <select
              id="fps"
              value={fps}
              disabled={isBusy}
              onChange={(e) => setFps(Number(e.target.value))}
            >
              <option value={24}>24 FPS</option>
              <option value={30}>30 FPS</option>
              <option value={60}>60 FPS</option>
            </select>
          </div>

          <div className="field">
            <label htmlFor="quality">Quality (1–100)</label>
            <input
              id="quality"
              type="number"
              min="1"
              max="100"
              value={quality}
              disabled={isBusy}
              onChange={(e) => setQuality(e.target.value)}
            />
          </div>
        </div>

        <div className="convert-footer">
          <span className="helper-note">
            <Server size={15} />
            Supports large presentations up to {health.data?.max_file_size_mb || 200} MB
          </span>

          <button
            type="button"
            className="btn btn-primary btn-lg"
            disabled={!file || isBusy || health.state !== 'online' || !engineReady}
            onClick={handleStartConversion}
          >
            {uploading ? (
              <>
                <Loader2 size={18} className="spin" />
                Uploading {uploadProgress}%
              </>
            ) : job?.status === 'queued' || job?.status === 'processing' ? (
              <>
                <Loader2 size={18} className="spin" />
                Exporting Slides...
              </>
            ) : (
              <>
                <Film size={18} />
                Convert Slides to Video
              </>
            )}
          </button>
        </div>

        {error && (
          <div className="alert alert-error" role="alert">
            <AlertCircle size={18} style={{ flexShrink: 0, marginTop: 2 }} />
            <div>{error}</div>
          </div>
        )}
      </section>

      {/* Progress Card */}
      {(uploading || job) && (
        <section className="card" aria-live="polite">
          <div className="card-header">
            <h2 className="card-title">
              {job?.status === 'completed' ? (
                <CheckCircle2 size={18} color="var(--success)" />
              ) : job?.status === 'failed' || job?.status === 'cancelled' ? (
                <AlertCircle size={18} color="var(--danger)" />
              ) : (
                <Loader2 size={18} className="spin" color="var(--accent)" />
              )}
              <span>
                {uploading
                  ? 'Uploading presentation...'
                  : job?.status === 'completed'
                  ? 'All Slide Videos Ready'
                  : job?.status === 'queued'
                  ? `Queued${job.queue_position ? ` (#${job.queue_position})` : ''}`
                  : job?.status === 'cancelled'
                  ? 'Conversion Cancelled'
                  : job?.status === 'failed'
                  ? 'Conversion Failed'
                  : animationsOn
                  ? 'Rendering with Microsoft PowerPoint'
                  : 'Rendering HD Slide Videos'}
              </span>
            </h2>

            {(job?.status === 'queued' || job?.status === 'processing') && (
              <button type="button" className="btn btn-danger-ghost btn-sm" onClick={handleCancelJob}>
                <X size={15} />
                Cancel
              </button>
            )}
          </div>

          <div className="progress-track">
            <div
              className="progress-fill"
              style={{
                width: `${uploading ? uploadProgress : job?.progress_percent ?? 0}%`,
              }}
            />
          </div>

          <div className="progress-stats">
            <span>
              {uploading
                ? `Sending file to worker (${uploadProgress}%)...`
                : job?.message || 'Preparing...'}
            </span>
            <span>
              {job?.total_slides > 0
                ? `${job.completed_slides} / ${job.total_slides} slides • `
                : ''}
              {uploading ? `${uploadProgress}%` : `${job?.progress_percent ?? 0}%`}
              {job?.elapsed_seconds ? ` • ${formatDuration(job.elapsed_seconds)}` : ''}
            </span>
          </div>

          {job?.status === 'failed' && job.error && (
            <div className="alert alert-error" role="alert">
              <AlertCircle size={18} style={{ flexShrink: 0, marginTop: 2 }} />
              <div>{job.error}</div>
            </div>
          )}
        </section>
      )}

      {/* Results Card (shows live as slides complete) */}
      {job?.slides?.length > 0 && (
        <section className="card" aria-labelledby="outputs-heading">
          <div className="card-header">
            <h2 id="outputs-heading" className="card-title">
              <Download size={18} />
              2. Download & Preview Videos ({job.slides.length}
              {job.total_slides ? ` / ${job.total_slides}` : ''})
            </h2>
          </div>

          <div className="export-actions">
            <span className="export-actions-label">Export Options:</span>

            {job.zip_ready && resolvedZipUrl && (
              <a
                href={resolvedZipUrl}
                download={job.zip_filename}
                className="btn btn-primary"
              >
                <FileArchive size={16} />
                Download All (ZIP • {formatBytes(job.zip_size_bytes)})
              </a>
            )}

            <button
              type="button"
              className="btn btn-success"
              onClick={handleSaveToFolder}
              disabled={folderSaving || !folderSupported}
              title={
                folderSupported
                  ? 'Pick a folder on your PC to save every Slide MP4 automatically'
                  : 'Use Chrome, Edge, or Opera to save directly to a chosen folder'
              }
            >
              {folderSaving ? (
                <Loader2 size={16} className="spin" />
              ) : (
                <FolderOpen size={16} />
              )}
              {folderSaving ? 'Saving to Folder...' : 'Choose Output Folder'}
            </button>

            <button
              type="button"
              className="btn btn-secondary"
              onClick={handleCopyAllLinks}
            >
              {copiedId === 'all-links' ? <Check size={16} /> : <Copy size={16} />}
              {copiedId === 'all-links' ? 'Copied Links!' : 'Copy All Links'}
            </button>
          </div>

          {!folderSupported && (
            <div className="alert alert-warn" style={{ marginTop: 0, marginBottom: 16 }}>
              <AlertCircle size={17} style={{ flexShrink: 0, marginTop: 2 }} />
              <div>
                Your browser doesn&apos;t support direct folder saving (File System Access API). Use{' '}
                <strong>Chrome, Edge, or Opera</strong> for &ldquo;Choose Output Folder&rdquo;, or
                use <strong>Download All (ZIP)</strong> below.
              </div>
            </div>
          )}

          {folderStatus && (
            <div className="alert alert-success" style={{ marginTop: 0, marginBottom: 16 }}>
              <CheckCircle2 size={17} style={{ flexShrink: 0, marginTop: 2 }} />
              <div>{folderStatus}</div>
            </div>
          )}

          {folderError && (
            <div className="alert alert-error" style={{ marginTop: 0, marginBottom: 16 }}>
              <AlertCircle size={17} style={{ flexShrink: 0, marginTop: 2 }} />
              <div>{folderError}</div>
            </div>
          )}

          <div className="slides-grid">
            {job.slides.map((slide) => {
              const streamUrl = resolveMediaUrl(slide.url);
              const downloadUrl = resolveMediaUrl(slide.download_url || slide.url);
              return (
                <article key={slide.filename} className="slide-card">
                  <video
                    className="slide-video"
                    controls
                    preload="metadata"
                    src={streamUrl}
                  />
                  <div className="slide-body">
                    <div className="slide-header">
                      <span className="slide-title">Slide {slide.index}</span>
                      <span className="slide-meta">
                        {slide.duration}s • {formatBytes(slide.size_bytes)}
                      </span>
                    </div>
                    <div className="slide-actions">
                      <a
                        href={downloadUrl}
                        download={slide.filename}
                        className="btn btn-primary btn-sm"
                      >
                        <Download size={14} />
                        Download MP4
                      </a>
                      <button
                        type="button"
                        className="btn btn-secondary btn-sm"
                        style={{ flex: '0 0 auto' }}
                        onClick={() => handleCopy(slide.filename, downloadUrl)}
                        title="Copy direct download link"
                      >
                        {copiedId === slide.filename ? <Check size={14} /> : <Link2 size={14} />}
                      </button>
                    </div>
                  </div>
                </article>
              );
            })}
          </div>
        </section>
      )}

      {/* Worker Connection Dialog */}
      <dialog
        ref={dialogRef}
        className="settings-dialog"
        onClick={(e) => {
          if (e.target === dialogRef.current) closeSettings();
        }}
      >
        <form className="dialog-inner" onSubmit={handleSaveSettings}>
          <div className="dialog-header">
            <h2>Conversion Server Settings</h2>
            <button
              type="button"
              className="btn-icon"
              onClick={closeSettings}
              aria-label="Close settings"
            >
              <X size={16} />
            </button>
          </div>

          <div className="dialog-body">
            <p className="dialog-hint">
              Point this frontend to either your <strong>Render / Railway Cloud Docker backend</strong>{' '}
              (free/public, static 10s HD videos) or your <strong>Windows Server with PowerPoint</strong>{' '}
              (native animations &amp; transitions). Set <code>VITE_API_URL</code> on Vercel so all
              visitors connect automatically with zero setup.
            </p>

            <div className="field">
              <label htmlFor="worker-url-input">Worker Base URL</label>
              <input
                id="worker-url-input"
                type="url"
                placeholder="https://your-tunnel.trycloudflare.com"
                value={draftUrl}
                onChange={(e) => setDraftUrl(e.target.value)}
                required
              />
            </div>

            <div className="field">
              <label htmlFor="worker-key-input">Worker API Key (optional)</label>
              <input
                id="worker-key-input"
                type="password"
                placeholder="Only needed if WORKER_API_KEY is set in backend/.env"
                value={draftKey}
                onChange={(e) => setDraftKey(e.target.value)}
              />
            </div>

            <div style={{ display: 'flex', gap: 10, alignItems: 'center', flexWrap: 'wrap' }}>
              <button
                type="button"
                className="btn btn-secondary btn-sm"
                onClick={handleTestConnection}
                disabled={testingConnection || !draftUrl.trim()}
              >
                {testingConnection ? (
                  <Loader2 size={14} className="spin" />
                ) : (
                  <RefreshCw size={14} />
                )}
                Test Connection
              </button>
              {testResult && (
                <span
                  style={{
                    fontSize: '0.82rem',
                    color: testResult.ok ? 'var(--success)' : 'var(--danger)',
                  }}
                >
                  {testResult.text}
                </span>
              )}
            </div>
          </div>

          <div className="dialog-footer">
            <button
              type="button"
              className="btn btn-secondary"
              onClick={() => {
                setDraftUrl('http://localhost:8000');
                setDraftKey('');
              }}
            >
              Use Localhost
            </button>
            <button type="submit" className="btn btn-primary">
              Save &amp; Connect
            </button>
          </div>
        </form>
      </dialog>

      <footer className="footer">
        SlideMotion •{' '}
        {animationsOn
          ? 'Microsoft PowerPoint Engine (Animations Preserved)'
          : engineReady
          ? 'Cloud HD Engine (LibreOffice + FFmpeg)'
          : 'PPT to HD Video Exporter'}
        {health.data?.queue_size > 0 && ` • ${health.data.queue_size} job(s) in queue`}
      </footer>
    </div>
  );
}
