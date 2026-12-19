const STORAGE_URL_KEY = 'slidemotion_worker_url';
const STORAGE_KEY_KEY = 'slidemotion_worker_api_key';

// Active Windows PowerPoint worker tunnel (overrides legacy static Render URL until updated in Settings or replaced here)
const WINDOWS_POWERPOINT_URL = 'https://accomplished-impose-sheet-fcc.trycloudflare.com';
const LEGACY_STATIC_HOST = 'ppt-to-video-web.onrender.com';

export function getDefaultWorkerUrl() {
  const envUrl = import.meta.env.VITE_API_URL || '';
  if (typeof window !== 'undefined') {
    const saved = window.localStorage.getItem(STORAGE_URL_KEY);
    if (saved && !saved.includes(LEGACY_STATIC_HOST)) {
      return normalizeBaseUrl(saved);
    }
  }
  if (envUrl && !envUrl.includes(LEGACY_STATIC_HOST)) {
    return normalizeBaseUrl(envUrl);
  }
  return normalizeBaseUrl(WINDOWS_POWERPOINT_URL || envUrl || 'http://localhost:8000');
}

export function getSavedApiKey() {
  if (typeof window === 'undefined') return '';
  return window.localStorage.getItem(STORAGE_KEY_KEY) || '';
}

export function saveWorkerConfig(url, apiKey) {
  const normalized = normalizeBaseUrl(url);
  if (typeof window !== 'undefined') {
    if (normalized) {
      window.localStorage.setItem(STORAGE_URL_KEY, normalized);
    } else {
      window.localStorage.removeItem(STORAGE_URL_KEY);
    }
    if (apiKey) {
      window.localStorage.setItem(STORAGE_KEY_KEY, apiKey);
    } else {
      window.localStorage.removeItem(STORAGE_KEY_KEY);
    }
  }
  return normalized;
}

export function normalizeBaseUrl(url) {
  return (url || '').trim().replace(/\/+$/, '');
}

/**
 * Rebuild any server-returned media/ZIP URL against the configured worker URL
 * so HTTPS reverse proxies / Cloudflare Tunnels never suffer mixed-content errors.
 */
export function resolveWorkerUrl(baseUrl, targetUrl, apiKey = '') {
  if (!targetUrl) return '';
  const base = normalizeBaseUrl(baseUrl);
  try {
    const parsed = new URL(targetUrl, base);
    const resolved = new URL(`${parsed.pathname}${parsed.search}`, base);
    if (apiKey && !resolved.searchParams.has('api_key')) {
      resolved.searchParams.set('api_key', apiKey);
    }
    return resolved.toString();
  } catch {
    return targetUrl;
  }
}

export function buildHeaders(apiKey) {
  const headers = {};
  if (apiKey) {
    headers['X-API-Key'] = apiKey;
  }
  return headers;
}

export async function checkWorkerHealth(baseUrl, signal) {
  const base = normalizeBaseUrl(baseUrl);
  if (!base) {
    throw new Error('Worker URL is not configured.');
  }
  const res = await fetch(`${base}/api/health`, {
    method: 'GET',
    signal,
  });
  if (!res.ok) {
    throw new Error(`Worker responded with HTTP ${res.status}`);
  }
  return res.json();
}

export function uploadPptJob({
  baseUrl,
  apiKey,
  file,
  options,
  onUploadProgress,
}) {
  return new Promise((resolve, reject) => {
    const base = normalizeBaseUrl(baseUrl);
    if (!base) {
      reject(new Error('Please configure your Windows Worker URL first.'));
      return;
    }

    const formData = new FormData();
    formData.append('file', file);
    formData.append('min_duration', String(options.minDuration));
    formData.append('resolution', String(options.resolution));
    formData.append('fps', String(options.fps));
    formData.append('quality', String(options.quality));

    const xhr = new XMLHttpRequest();
    xhr.open('POST', `${base}/api/jobs`, true);
    if (apiKey) {
      xhr.setRequestHeader('X-API-Key', apiKey);
    }

    xhr.upload.onprogress = (event) => {
      if (event.lengthComputable && typeof onUploadProgress === 'function') {
        const percent = Math.round((event.loaded / event.total) * 100);
        onUploadProgress(percent);
      }
    };

    xhr.onload = () => {
      let payload = null;
      try {
        payload = JSON.parse(xhr.responseText);
      } catch {
        payload = null;
      }

      if (xhr.status >= 200 && xhr.status < 300 && payload) {
        resolve(payload);
      } else {
        const message =
          payload?.detail ||
          `Upload failed (HTTP ${xhr.status}). Check that the Windows worker is running.`;
        reject(new Error(message));
      }
    };

    xhr.onerror = () => {
      reject(
        new Error(
          'Could not reach the Windows PowerPoint worker. Verify the worker URL, tunnel, and CORS settings.'
        )
      );
    };

    xhr.send(formData);
  });
}

export async function fetchJobStatus(baseUrl, apiKey, jobId, signal) {
  const base = normalizeBaseUrl(baseUrl);
  const res = await fetch(`${base}/api/jobs/${jobId}`, {
    headers: buildHeaders(apiKey),
    signal,
  });
  let payload = null;
  try {
    payload = await res.json();
  } catch {
    payload = null;
  }
  if (!res.ok) {
    const err = new Error(payload?.detail || `Failed to fetch status (HTTP ${res.status})`);
    err.status = res.status;
    throw err;
  }
  return payload;
}

export async function cancelJob(baseUrl, apiKey, jobId) {
  const base = normalizeBaseUrl(baseUrl);
  const res = await fetch(`${base}/api/jobs/${jobId}/cancel`, {
    method: 'POST',
    headers: buildHeaders(apiKey),
  });
  if (!res.ok) {
    let detail = '';
    try {
      const data = await res.json();
      detail = data?.detail || '';
    } catch {
      detail = '';
    }
    throw new Error(detail || `Failed to cancel job (HTTP ${res.status})`);
  }
  return res.json();
}

export function formatBytes(bytes) {
  if (!bytes || bytes <= 0) return '0 B';
  const units = ['B', 'KB', 'MB', 'GB'];
  const exp = Math.min(units.length - 1, Math.floor(Math.log(bytes) / Math.log(1024)));
  const val = bytes / Math.pow(1024, exp);
  return `${val >= 10 || exp === 0 ? val.toFixed(0) : val.toFixed(1)} ${units[exp]}`;
}

export function formatDuration(seconds) {
  if (seconds == null || Number.isNaN(Number(seconds))) return '0s';
  const total = Math.max(0, Math.round(Number(seconds)));
  const mins = Math.floor(total / 60);
  const secs = total % 60;
  return mins > 0 ? `${mins}m ${secs}s` : `${secs}s`;
}
