"""Extract timestamped frames and the audio track from a video with headless Chrome.

Chrome decodes the MP4, renders each requested timestamp to a canvas and hands back JPEG
bytes; the audio is decoded through Web Audio and written as 16 kHz mono WAV. Output goes
to the material's analysis directory, for example
``internal/tmp/analysis/<period>/<素材名>/``.
"""

import argparse
import base64
import json
import shutil
import subprocess
import tempfile
import time
import urllib.request
from pathlib import Path

import websocket


CHROME_CANDIDATES = (
    Path("C:/Program Files/Google/Chrome/Application/chrome.exe"),
    Path("C:/Program Files (x86)/Google/Chrome/Application/chrome.exe"),
)
DEFAULT_FRAME_TIMES = (0, 0.25, 0.5, 1, 1.5, 2, 2.5, 3, 4, 5, 7, 10, 14, 18, 22, 26, 30, 35, 40, 45, 50, 60, 75, 90, 120)
FRAME_WIDTH = 450
JPEG_QUALITY = 0.78
AUDIO_RATE = 16000
CHUNK_SIZE = 2_000_000
POLL_INTERVAL = 0.5
LAUNCH_TIMEOUT = 30
STEP_TIMEOUT = 300

PAGE_TEMPLATE = """<!doctype html><meta charset=utf-8><title>{title}</title><pre id="out"></pre>
<script>
const out = document.getElementById('out');
const fail = (message) => {{ window.__error = String(message); window.__done = true; }};
window.__chunk = (start, size) => out.textContent.slice(start, start + size);
window.__length = () => out.textContent.length;
{script}
</script>"""

FRAME_SCRIPT = """const video = document.createElement('video');
video.muted = true;
video.src = {url!r};
video.onerror = () => fail('video error ' + (video.error && video.error.code));
video.addEventListener('loadeddata', async () => {{
  try {{
    const times = [...new Set({times!r}.concat([Number((video.duration - 0.2).toFixed(2))])
      .filter((t) => t >= 0 && t < video.duration))];
    const canvas = document.createElement('canvas');
    canvas.width = {width};
    canvas.height = Math.round(video.videoHeight * {width} / video.videoWidth);
    const context = canvas.getContext('2d');
    const frames = [];
    for (const t of times) {{
      await new Promise((resolve) => {{ video.onseeked = resolve; video.currentTime = t; }});
      context.drawImage(video, 0, 0, canvas.width, canvas.height);
      frames.push([t, canvas.toDataURL('image/jpeg', {quality}).split(',')[1]]);
    }}
    out.textContent = JSON.stringify({{
      duration: video.duration, width: video.videoWidth, height: video.videoHeight, frames,
    }});
  }} catch (error) {{ fail(error); }}
  window.__done = true;
}});"""

AUDIO_SCRIPT = """(async () => {{
  try {{
    const response = await fetch({url!r});
    const context = new OfflineAudioContext(1, 1, {rate});
    const decoded = await context.decodeAudioData(await response.arrayBuffer());
    const length = decoded.length;
    const channels = decoded.numberOfChannels;
    const mono = new Float32Array(length);
    for (let c = 0; c < channels; c++) {{
      const data = decoded.getChannelData(c);
      for (let i = 0; i < length; i++) mono[i] += data[i] / channels;
    }}
    const bytes = new Uint8Array(44 + length * 2);
    const view = new DataView(bytes.buffer);
    const write = (offset, text) => {{ for (let i = 0; i < text.length; i++) bytes[offset + i] = text.charCodeAt(i); }};
    write(0, 'RIFF'); view.setUint32(4, 36 + length * 2, true); write(8, 'WAVE');
    write(12, 'fmt '); view.setUint32(16, 16, true); view.setUint16(20, 1, true);
    view.setUint16(22, 1, true); view.setUint32(24, {rate}, true);
    view.setUint32(28, {rate} * 2, true); view.setUint16(32, 2, true); view.setUint16(34, 16, true);
    write(36, 'data'); view.setUint32(40, length * 2, true);
    for (let i = 0; i < length; i++) {{
      const sample = Math.max(-1, Math.min(1, mono[i]));
      view.setInt16(44 + i * 2, sample < 0 ? sample * 0x8000 : sample * 0x7FFF, true);
    }}
    let binary = '';
    for (let i = 0; i < bytes.length; i += 32768) {{
      binary += String.fromCharCode.apply(null, bytes.subarray(i, i + 32768));
    }}
    out.textContent = btoa(binary);
    window.__meta = JSON.stringify({{ rate: decoded.sampleRate, channels, length }});
  }} catch (error) {{ fail(error); }}
  window.__done = true;
}})();"""


def find_chrome():
    for candidate in CHROME_CANDIDATES:
        if candidate.is_file():
            return candidate
    raise FileNotFoundError("找不到 Chrome，请在 CHROME_CANDIDATES 中补充安装路径")


class ChromePage:
    """Drive a single headless Chrome tab through the DevTools protocol."""

    def __init__(self, profile_dir):
        self.profile_dir = profile_dir
        self.process = None
        self.socket = None
        self.message_id = 0

    def launch(self):
        self.process = subprocess.Popen(
            [
                str(find_chrome()), "--headless=new", "--remote-debugging-port=0",
                f"--user-data-dir={self.profile_dir}", "--no-first-run", "--no-default-browser-check",
                "--disable-extensions", "--disable-sync", "--disable-background-networking",
                "--disable-component-update", "--disable-crash-reporter", "--disable-breakpad",
                "--autoplay-policy=no-user-gesture-required", "--allow-file-access-from-files",
                "--mute-audio", "--window-size=480,960", "about:blank",
            ],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
        )
        port_file = self.profile_dir / "DevToolsActivePort"
        deadline = time.monotonic() + LAUNCH_TIMEOUT
        while not port_file.is_file():
            if self.process.poll() is not None:
                raise RuntimeError(f"Chrome 启动后退出，返回码 {self.process.returncode}")
            if time.monotonic() > deadline:
                raise TimeoutError("等待 Chrome 写入 DevToolsActivePort 超时")
            time.sleep(0.2)
        port = port_file.read_text(encoding="utf-8").splitlines()[0].strip()
        with urllib.request.urlopen(f"http://127.0.0.1:{port}/json", timeout=LAUNCH_TIMEOUT) as response:
            targets = json.load(response)
        page = next((target for target in targets if target.get("type") == "page"), None)
        if page is None:
            raise RuntimeError("Chrome 未提供页面调试目标")
        self.socket = websocket.create_connection(page["webSocketDebuggerUrl"], suppress_origin=True)
        self.socket.settimeout(60)
        self.send("Page.enable")
        self.send("Runtime.enable")

    def send(self, method, params=None):
        self.message_id += 1
        message_id = self.message_id
        self.socket.send(json.dumps({"id": message_id, "method": method, "params": params or {}}))
        while True:
            message = json.loads(self.socket.recv())
            if message.get("id") != message_id:
                continue
            if "error" in message:
                raise RuntimeError(f"{method} 失败：{message['error']}")
            return message.get("result", {})

    def evaluate(self, expression):
        result = self.send("Runtime.evaluate", {"expression": expression, "returnByValue": True, "awaitPromise": True})
        if "exceptionDetails" in result:
            raise RuntimeError(f"页面脚本异常：{result['exceptionDetails'].get('text')} {result['exceptionDetails'].get('exception', {}).get('description', '')}")
        return result.get("result", {}).get("value")

    def run_page(self, path, timeout=STEP_TIMEOUT):
        self.send("Page.navigate", {"url": path.as_uri()})
        deadline = time.monotonic() + timeout
        while self.evaluate("window.__done !== true"):
            if time.monotonic() > deadline:
                raise TimeoutError(f"{path.name} 在 {timeout} 秒内未完成")
            time.sleep(POLL_INTERVAL)
        error = self.evaluate("window.__error || null")
        if error:
            raise RuntimeError(f"{path.name} 报告错误：{error}")

    def pull_text(self):
        length = self.evaluate("window.__length()")
        parts = []
        received = 0
        while received < length:
            part = self.evaluate(f"window.__chunk({received}, {CHUNK_SIZE})")
            parts.append(part)
            received += len(part)
        return "".join(parts)

    def close(self):
        if self.socket is not None:
            self.socket.close()
        if self.process is not None and self.process.poll() is None:
            self.process.kill()
            self.process.wait(timeout=10)


def write_page(path, title, script):
    path.write_text(PAGE_TEMPLATE.format(title=title, script=script), encoding="utf-8")


def extract_frames(page, video, output_dir, times):
    scan = output_dir / "scan.html"
    write_page(
        scan, "frames",
        FRAME_SCRIPT.format(url=video.as_uri(), times=list(times), width=FRAME_WIDTH, quality=JPEG_QUALITY),
    )
    page.run_page(scan)
    result = json.loads(page.pull_text())
    for moment, jpeg in result["frames"]:
        (output_dir / f"{moment:07.2f}.jpg").write_bytes(base64.b64decode(jpeg))
    return result


def extract_audio(page, video, output_dir):
    scan = output_dir / "scan-audio.html"
    write_page(scan, "audio", AUDIO_SCRIPT.format(url=video.as_uri(), rate=AUDIO_RATE))
    page.run_page(scan)
    wav = base64.b64decode(page.pull_text())
    (output_dir / "audio.wav").write_bytes(wav)
    return json.loads(page.evaluate("window.__meta"))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--video", type=Path, required=True)
    parser.add_argument("--output-dir", type=Path, required=True, help="素材的分析目录")
    parser.add_argument("--times", type=float, nargs="*", default=DEFAULT_FRAME_TIMES, help="抽帧时间点（秒）")
    parser.add_argument("--skip-audio", action="store_true")
    parser.add_argument("--keep-profile", action="store_true", help="保留 Chrome 配置目录用于排查")
    args = parser.parse_args()

    video = args.video.resolve()
    if not video.is_file():
        parser.error(f"视频不存在：{video}")
    output_dir = args.output_dir.resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    profile_dir = Path(tempfile.mkdtemp(prefix="chrome-media-"))
    page = ChromePage(profile_dir)
    try:
        page.launch()
        frames = extract_frames(page, video, output_dir, args.times)
        print(f"抽帧 {len(frames['frames'])} 张，源视频 {frames['width']}x{frames['height']}，时长 {frames['duration']:.2f} 秒", flush=True)
        if not args.skip_audio:
            audio = extract_audio(page, video, output_dir)
            print(f"音轨 {audio['length'] / audio['rate']:.2f} 秒，{audio['rate']} Hz，源声道 {audio['channels']}", flush=True)
    finally:
        page.close()
        if args.keep_profile:
            print(f"Chrome 配置目录：{profile_dir}")
        else:
            shutil.rmtree(profile_dir, ignore_errors=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
