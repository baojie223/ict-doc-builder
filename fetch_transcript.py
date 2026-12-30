"""Fetch timestamped English transcript + duration for an ICT Mentorship video."""
import argparse
import os
import re
import subprocess
import sys
import time
import imageio_ffmpeg
from youtube_transcript_api import YouTubeTranscriptApi

VIDEO_DIR = r"C:\Users\ROG\OneDrive\Videos\2022 ICT Mentorship"


def find_video_by_episode(ep_num: int, video_dir: str = VIDEO_DIR) -> str:
    pattern = re.compile(rf"Episode\s+{ep_num}\b", re.IGNORECASE)
    for name in sorted(os.listdir(video_dir)):
        if name.endswith((".webm", ".mp4", ".mkv")) and pattern.search(name):
            return os.path.join(video_dir, name)
    raise FileNotFoundError(f"Episode {ep_num} not found in {video_dir}")


def parse_youtube_id(video_path: str) -> str:
    m = re.search(r"\[([A-Za-z0-9_-]{11})\]", os.path.basename(video_path))
    if not m:
        raise ValueError(f"No YouTube ID found in filename: {video_path}")
    return m.group(1)


def get_video_duration(video_path: str) -> str:
    ffmpeg = imageio_ffmpeg.get_ffmpeg_exe()
    p = subprocess.run([ffmpeg, "-i", video_path], capture_output=True, text=True)
    m = re.search(r"Duration:\s*([0-9:.]+)", p.stderr)
    return m.group(1) if m else "unknown"


def fetch_transcript(video_path: str, out_txt: str) -> int:
    vid = parse_youtube_id(video_path)
    api = YouTubeTranscriptApi()
    tr = api.fetch(vid, languages=["en"])
    lines = [f"[{int(s.start // 60):02d}:{int(s.start % 60):02d}] {s.text}" for s in tr]
    os.makedirs(os.path.dirname(out_txt), exist_ok=True)
    with open(out_txt, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    return len(lines)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--ep", type=int, required=True, help="Episode number (e.g. 3)")
    parser.add_argument("--out-dir", required=True, help="Output working directory")
    parser.add_argument("--video-dir", default=VIDEO_DIR)
    args = parser.parse_args()

    t0 = time.perf_counter()
    video_path = find_video_by_episode(args.ep, args.video_dir)
    duration = get_video_duration(video_path)
    out_txt = os.path.join(args.out_dir, "transcript.txt")
    count = fetch_transcript(video_path, out_txt)
    elapsed = time.perf_counter() - t0
    print(f"VIDEO: {video_path}")
    print(f"DURATION: {duration}")
    print(f"TRANSCRIPT: {out_txt} ({count} lines) in {elapsed:.2f}s")


if __name__ == "__main__":
    main()
