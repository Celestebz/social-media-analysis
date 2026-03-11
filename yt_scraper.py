"""YouTube MHL100 Data Scraper - Extracts video metadata and comments."""
import json
import subprocess
import sys
import os

# Target video IDs from search results (MHL100 related)
VIDEO_IDS = [
    "aQ-EYld7S2g",   # MOOER MHL 100 GUITAR
    "-Mq8k0oejLw",   # Mooer MHL100 review (Chinese)
    "KoXsRxDPPcY",   # MOOER Guitar MHL100 MOOER AMP F40 i
    "ixGToMm1afg",   # MOOER Guitar MHL100 MOOER AMP F40 i (another)
]

OUTPUT_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "yt_data.json")

def get_video_info(video_id):
    """Get video metadata using yt-dlp."""
    url = f"https://www.youtube.com/watch?v={video_id}"
    try:
        result = subprocess.run(
            [sys.executable, "-m", "yt_dlp",
             "--skip-download",
             "--no-warnings",
             "--dump-json",
             "--no-check-certificates",
             url],
            capture_output=True, timeout=120
        )
        if result.returncode == 0 and result.stdout.strip():
            stdout_text = result.stdout.decode('utf-8', errors='replace')
            data = json.loads(stdout_text.strip())
            return {
                "id": data.get("id", video_id),
                "title": data.get("title", "N/A"),
                "view_count": data.get("view_count", 0),
                "like_count": data.get("like_count", 0),
                "comment_count": data.get("comment_count", 0),
                "upload_date": data.get("upload_date", "N/A"),
                "uploader": data.get("uploader", "N/A"),
                "channel_id": data.get("channel_id", "N/A"),
                "channel_url": data.get("channel_url", "N/A"),
                "webpage_url": data.get("webpage_url", url),
                "description": data.get("description", "")[:500],
                "duration": data.get("duration", 0),
                "categories": data.get("categories", []),
                "tags": data.get("tags", [])[:10],
            }
        else:
            stderr_text = result.stderr.decode('utf-8', errors='replace')
            print(f"  [WARN] yt-dlp failed for {video_id}: {stderr_text[:200]}", file=sys.stderr)
            return None
    except subprocess.TimeoutExpired:
        print(f"  [WARN] Timeout for {video_id}", file=sys.stderr)
        return None
    except Exception as e:
        print(f"  [ERROR] {video_id}: {e}", file=sys.stderr)
        return None

def get_comments(video_id, max_comments=50):
    """Get video comments using yt-dlp."""
    url = f"https://www.youtube.com/watch?v={video_id}"
    try:
        result = subprocess.run(
            [sys.executable, "-m", "yt_dlp",
             "--skip-download",
             "--no-warnings",
             "--write-comments",
             "--no-check-certificates",
             "--dump-json",
             "--extractor-args", f"youtube:max_comments={max_comments},all,100",
             url],
            capture_output=True, timeout=180
        )
        if result.returncode == 0 and result.stdout.strip():
            stdout_text = result.stdout.decode('utf-8', errors='replace')
            data = json.loads(stdout_text.strip())
            comments_raw = data.get("comments", [])
            comments = []
            for c in comments_raw[:max_comments]:
                comments.append({
                    "author": c.get("author", "N/A"),
                    "author_id": c.get("author_id", "N/A"),
                    "text": c.get("text", ""),
                    "like_count": c.get("like_count", 0),
                    "timestamp": c.get("timestamp", 0),
                    "time_text": c.get("_time_text", ""),
                })
            return comments
        return []
    except subprocess.TimeoutExpired:
        print(f"  [WARN] Comment timeout for {video_id}", file=sys.stderr)
        return []
    except Exception as e:
        print(f"  [ERROR] Comments {video_id}: {e}", file=sys.stderr)
        return []

def main():
    all_data = []
    
    for vid in VIDEO_IDS:
        print(f"Processing video: {vid}...", flush=True)
        info = get_video_info(vid)
        if info:
            print(f"  Title: {info['title']}", flush=True)
            print(f"  Uploader: {info['uploader']}", flush=True)
            print(f"  Views: {info['view_count']}, Likes: {info['like_count']}", flush=True)
            
            print(f"  Fetching comments...", flush=True)
            comments = get_comments(vid)
            print(f"  Got {len(comments)} comments", flush=True)
            
            info["comments"] = comments
            all_data.append(info)
        else:
            print(f"  [SKIP] Could not retrieve data for {vid}", flush=True)
    
    with open(OUTPUT_FILE, 'w', encoding='utf-8') as f:
        json.dump(all_data, f, ensure_ascii=False, indent=2)
    
    print(f"\nSaved {len(all_data)} videos to {OUTPUT_FILE}", flush=True)

if __name__ == "__main__":
    main()
