/**
 * Helper for saving all exported MP4 videos directly into a user-selected
 * local folder using the browser File System Access API (Chrome, Edge, Opera).
 */

export function isFolderPickerSupported() {
  return typeof window !== 'undefined' && typeof window.showDirectoryPicker === 'function';
}

export async function saveSlidesToSelectedFolder({
  slides,
  deckName,
  apiKey,
  resolveUrl,
  onProgress,
}) {
  if (!isFolderPickerSupported()) {
    throw new Error(
      'Direct folder selection is supported in Chromium browsers (Chrome, Edge, Opera). Please use Download All (ZIP) on this browser.'
    );
  }

  const rootHandle = await window.showDirectoryPicker({
    mode: 'readwrite',
    startIn: 'videos',
  });

  // Create a subfolder named after the presentation (just like the desktop script)
  const folderName = (deckName || 'exported_slides').replace(/[<>:"/\\|?*]+/g, '_');
  const targetDir = await rootHandle.getDirectoryHandle(folderName, { create: true });

  const total = slides.length;
  for (let idx = 0; idx < total; idx += 1) {
    const slide = slides[idx];
    if (typeof onProgress === 'function') {
      onProgress({
        current: idx + 1,
        total,
        filename: slide.filename,
        folderName: `${rootHandle.name}/${folderName}`,
      });
    }

    const downloadUrl = resolveUrl(slide.download_url || slide.url);
    const headers = apiKey ? { 'X-API-Key': apiKey } : undefined;
    const response = await fetch(downloadUrl, { headers });
    if (!response.ok) {
      throw new Error(`Failed to download ${slide.filename} (HTTP ${response.status})`);
    }

    const fileHandle = await targetDir.getFileHandle(slide.filename, { create: true });
    const writable = await fileHandle.createWritable();

    if (response.body && typeof response.body.pipeTo === 'function') {
      await response.body.pipeTo(writable);
    } else {
      const blob = await response.blob();
      await writable.write(blob);
      await writable.close();
    }
  }

  return {
    savedCount: total,
    folderDisplay: `${rootHandle.name}/${folderName}`,
  };
}
