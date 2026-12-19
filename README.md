# SlideMotion — Online PPT to HD Video Exporter

A public-ready web app where **anyone can open the website, upload a `.pptx` file, and download 10-second Full HD MP4 slide videos** — with **zero downloads or installs** for visitors.

Every export gives visitors all 3 options:
1. **Download All (ZIP)** — `<deck_name>_videos.zip`
2. **Choose Output Folder** — saves each `Slide_1.mp4`, `Slide_2.mp4`, ... directly into a chosen folder (Chrome, Edge, Opera)
3. **Individual MP4 Download Links** — with inline video preview + Copy Link + Copy All Links

---

## Choose Your Public Cloud Hosting Mode

The backend automatically supports **two engines** (`CONVERTER_ENGINE=auto|libreoffice|powerpoint`):

| Mode | Where Backend Runs | Visitor Setup | Animations & Transitions? | Monthly Cost |
| :--- | :--- | :--- | :--- | :--- |
| **Option 1: Cloud Docker (Free / Low Cost)** | **Render / Railway / Fly.io / Cloud Run** using `backend/Dockerfile` (`LibreOffice` + `Poppler` + `FFmpeg`) | **None — anyone opens the Vercel URL and uses it** | **No** (static 10s HD slide videos; text, images, tables & charts look crisp) | **Free** (Render free tier sleeps when idle) or ~$5–7/mo always-on |
| **Option 2: Cloud Windows VM (PowerPoint)** | **AWS EC2 Windows / Azure Windows VM** with Microsoft PowerPoint installed | **None — anyone opens the Vercel URL and uses it** | **Yes** — exact native PowerPoint animations, transitions & timings | **Paid** (~$30–$80+/mo VM + Office license) |

> **Why can't animations be free on Vercel/Render?** Microsoft PowerPoint is proprietary Windows desktop software that cannot run on Linux containers (Vercel, Render free tier, Railway, Fly.io). Option 1 gives you free/easy public hosting right now; Option 2 gives you full PowerPoint animations hosted in the cloud 24/7 with no local PC needed.

---

## Deploy Option 1: 100% Online, Free / Zero Downloads (Vercel + Render)

### 1. Push this folder to a GitHub repository
Create a new GitHub repo and push `ppt-to-video-web/`.

### 2. Deploy the Backend on Render (Docker)
1. Go to [Render](https://render.com) → **New → Blueprint** (or **Web Service**) and select your GitHub repo.
2. Render automatically detects [`render.yaml`](./render.yaml) (`backend/Dockerfile` with LibreOffice + Poppler + FFmpeg + fonts).
   *(Manual settings if not using Blueprint: Root Directory `backend`, Runtime `Docker`, Health Check Path `/api/health`, Env Var `CONVERTER_ENGINE=libreoffice`.)*
3. Click **Deploy** and copy your public backend URL (e.g. `https://slidemotion-ppt-backend.onrender.com`).

*(Note: On Render's Free plan, the server sleeps after ~15 minutes of inactivity and takes ~30–50 seconds to wake up on the first visit. Upgrade to Starter for always-on speed.)*

### 3. Deploy the Frontend on Vercel
1. Go to [Vercel](https://vercel.com) → **Add New → Project** and select the same GitHub repo.
2. Set **Root Directory** to `frontend` (auto-detects **Vite**).
3. Add Environment Variable:
   - `VITE_API_URL` = your Render backend URL (e.g. `https://slidemotion-ppt-backend.onrender.com`)
4. Click **Deploy**.

Done! Share the Vercel URL with anyone — they just open it, upload a `.pptx`, and download their videos.

---

## Deploy Option 2: 100% Online WITH Animations & Transitions (Vercel + Windows Cloud VM)

To preserve **exact Microsoft PowerPoint animations & transitions** for all visitors without running anything on your own laptop:

1. Provision a **Windows Server VM** (Azure, AWS EC2 Windows, or Windows VPS) and install **Microsoft PowerPoint** + **Python 3.9+**.
2. Copy the `backend/` folder to the VM and set in `backend/.env`:
   ```env
   CONVERTER_ENGINE=powerpoint
   ALLOWED_ORIGINS=https://your-app.vercel.app
   ```
3. Run `backend/start_worker.bat` (or register it as a Windows service / NSSM startup task so it runs 24/7).
4. Expose port `8000` via HTTPS (named **Cloudflare Tunnel** or Caddy/Nginx reverse proxy) to get a permanent HTTPS domain.
5. Set `VITE_API_URL` on Vercel to that HTTPS URL and redeploy.

The header badge on your live site will automatically switch to **PowerPoint Ready • Animations**.

---

## Security Tip (Optional)

If you want only authorized users to convert files on your server, set `WORKER_API_KEY=your-secret` in the backend environment variables and enter it once in the app's **Settings** dialog.

---

## Folder Structure

```
ppt-to-video-web/
├── render.yaml                  # One-click Render Docker deployment blueprint
├── README.md
├── backend/
│   ├── Dockerfile               # Linux cloud container (LibreOffice + Poppler + FFmpeg)
│   ├── .dockerignore
│   ├── main.py                  # FastAPI server (auto/powerpoint/libreoffice engine switch)
│   ├── ppt_converter.py         # Native Windows PowerPoint COM engine (animations preserved)
│   ├── libreoffice_converter.py # Cloud Linux static HD MP4 engine
│   ├── requirements.txt         # Windows dependencies (includes pywin32)
│   ├── requirements-linux.txt   # Linux cloud dependencies
│   ├── .env.example
│   └── start_worker.bat         # One-click Windows launcher (for VM or local testing)
└── frontend/
    ├── package.json
    ├── vite.config.js
    ├── vercel.json              # Vercel SPA & security header config
    ├── .env.example
    ├── index.html
    └── src/
        ├── main.jsx
        ├── App.jsx              # Upload, live progress, previews, ZIP + folder + links
        ├── api.js               # Upload progress, polling, auth & HTTPS URL resolution
        ├── styles.css
        └── utils/
            └── folderExport.js  # File System Access API folder picker export
```
