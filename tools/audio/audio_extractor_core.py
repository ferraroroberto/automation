import json
import logging
import subprocess
import sys
from pathlib import Path
from typing import Dict, List

# Configure logging
logger = logging.getLogger(__name__)

# Suppress the console window ffmpeg/ffprobe would otherwise flash on every
# spawn when this module runs under a console-less parent (pythonw, a GUI).
# Repo-root shared helper (scripts run from their own folder, so add the root).
sys.path.append(str(Path(__file__).resolve().parents[2]))
from common.no_window import NO_WINDOW as _NO_WINDOW  # noqa: E402

# A version or stream probe answers in well under a second; 30 s means a wedged child.
_PROBE_TIMEOUT_S = 30
# A feature-length video re-encoded to MP3 legitimately runs for minutes; 30 min bounds a stuck ffmpeg.
_EXTRACT_TIMEOUT_S = 1800


def _mp3_path(output_file: Path) -> Path:
    """Append `.mp3` to the output name.

    `Path.with_suffix` would replace the last dotted part of a name like
    `Movie.2020.1080p_audio_unified`, collapsing every output of a dotted
    video name onto the same file.
    """
    return output_file.with_name(output_file.name + ".mp3")


class AudioExtractor:
    """Extracts audio tracks from video files using FFmpeg."""

    def __init__(self, input_directory: str = None):
        """Initialize the audio extractor.

        Args:
            input_directory: Directory containing video files. Defaults to current directory.
        """
        self.input_directory = Path(input_directory) if input_directory else Path.cwd()
        self.supported_formats = {'.mkv', '.mp4'}

    def check_ffmpeg(self) -> bool:
        """Check if FFmpeg and FFprobe are available."""
        try:
            subprocess.run(['ffmpeg', '-version'], capture_output=True, check=True, creationflags=_NO_WINDOW, timeout=_PROBE_TIMEOUT_S)
            subprocess.run(['ffprobe', '-version'], capture_output=True, check=True, creationflags=_NO_WINDOW, timeout=_PROBE_TIMEOUT_S)
            return True
        except subprocess.TimeoutExpired:
            logger.error(f"FFmpeg or FFprobe did not answer a version check within {_PROBE_TIMEOUT_S}s.")
            return False
        except (subprocess.CalledProcessError, FileNotFoundError):
            logger.error("FFmpeg or FFprobe not found. Please install FFmpeg.")
            return False
    
    def get_audio_tracks(self, video_file: Path) -> List[Dict]:
        """Get information about audio tracks in a video file.
        
        Args:
            video_file: Path to the video file.
            
        Returns:
            List of dictionaries containing audio track information.
        """
        try:
            cmd = [
                'ffprobe',
                '-v', 'error',
                '-select_streams', 'a',
                '-show_entries', 'stream=index,codec_name,codec_type,tags',
                '-of', 'json',
                str(video_file)
            ]
            
            result = subprocess.run(cmd, capture_output=True, text=True, check=True, creationflags=_NO_WINDOW, timeout=_PROBE_TIMEOUT_S)
            data = json.loads(result.stdout)
            
            audio_tracks = []
            for stream in data.get('streams', []):
                if stream.get('codec_type') == 'audio':
                    track_info = {
                        'index': stream['index'],
                        'codec': stream.get('codec_name', 'unknown'),
                        'language': stream.get('tags', {}).get('language', 'und'),
                        'title': stream.get('tags', {}).get('title', '')
                    }
                    audio_tracks.append(track_info)
            
            return audio_tracks
            
        except subprocess.TimeoutExpired:
            logger.error(f"FFprobe timed out after {_PROBE_TIMEOUT_S}s reading audio tracks from {video_file.name}")
            return []
        except subprocess.CalledProcessError as e:
            logger.error(f"Error getting audio tracks from {video_file.name}: {e}")
            return []
        except json.JSONDecodeError as e:
            logger.error(f"Error parsing FFprobe output for {video_file.name}: {e}")
            return []
    
    def extract_audio_track(self, video_file: Path, track_index: int, output_file: Path) -> bool:
        """Extract a single audio track from a video file.
        
        Args:
            video_file: Path to the video file.
            track_index: Index of the audio track to extract.
            output_file: Path for the output audio file.
            
        Returns:
            True if extraction was successful, False otherwise.
        """
        try:
            cmd = [
                'ffmpeg',
                '-i', str(video_file),
                '-map', f'0:a:{track_index}',
                '-c:a', 'libmp3lame',
                '-b:a', '192k',
                '-y',
                str(_mp3_path(output_file))
            ]
            
            subprocess.run(cmd, capture_output=True, check=True, creationflags=_NO_WINDOW, timeout=_EXTRACT_TIMEOUT_S)
            logger.info(f"Extracted track {track_index} to {_mp3_path(output_file).name}")
            return True

        except subprocess.TimeoutExpired:
            logger.error(f"FFmpeg timed out after {_EXTRACT_TIMEOUT_S}s extracting track {track_index} from {video_file.name}")
            return False
        except subprocess.CalledProcessError as e:
            logger.error(f"Error extracting track {track_index} from {video_file.name}: {e}")
            return False
    
    def extract_all_audio_unified(self, video_file: Path, output_file: Path) -> bool:
        """Extract all audio tracks into a single unified file by mixing them together.
        
        Args:
            video_file: Path to the video file.
            output_file: Path for the output audio file.
            
        Returns:
            True if extraction was successful, False otherwise.
        """
        try:
            audio_tracks = self.get_audio_tracks(video_file)
            num_tracks = len(audio_tracks)
            
            if num_tracks == 1:
                # If only one track, just extract it
                cmd = [
                    'ffmpeg',
                    '-i', str(video_file),
                    '-map', '0:a:0',
                    '-c:a', 'libmp3lame',
                    '-b:a', '192k',
                    '-y',
                    str(_mp3_path(output_file))
                ]
            else:
                # Mix multiple tracks together
                inputs = ' '.join([f'[0:a:{i}]' for i in range(num_tracks)])
                filter_complex = f'{inputs}amix=inputs={num_tracks}:duration=longest[out]'
                
                cmd = [
                    'ffmpeg',
                    '-i', str(video_file),
                    '-filter_complex', filter_complex,
                    '-map', '[out]',
                    '-c:a', 'libmp3lame',
                    '-b:a', '192k',
                    '-y',
                    str(_mp3_path(output_file))
                ]
            
            subprocess.run(cmd, capture_output=True, check=True, creationflags=_NO_WINDOW, timeout=_EXTRACT_TIMEOUT_S)
            logger.info(f"Extracted and mixed all audio tracks to {_mp3_path(output_file).name}")
            return True

        except subprocess.TimeoutExpired:
            logger.error(f"FFmpeg timed out after {_EXTRACT_TIMEOUT_S}s mixing audio from {video_file.name}")
            return False
        except subprocess.CalledProcessError as e:
            logger.error(f"Error extracting unified audio from {video_file.name}: {e}")
            return False
    
    def process_video_file(
        self,
        video_file: Path,
        extract_unified: bool = True,
        extract_individual: bool = True,
    ) -> None:
        """Process a single video file and extract its audio tracks.
        
        Args:
            video_file: Path to the video file.
            extract_unified: Write the mixed-down `_audio_unified.mp3`.
            extract_individual: Write one `_audio_track{N}.mp3` per track, when
                the video has more than one audio track.
        """
        logger.info(f"Processing {video_file.name}")

        if not extract_unified and not extract_individual:
            logger.warning(f"Nothing to extract for {video_file.name} - both outputs disabled")
            return
        
        audio_tracks = self.get_audio_tracks(video_file)
        
        if not audio_tracks:
            logger.warning(f"No audio tracks found in {video_file.name}")
            return
        
        base_name = video_file.stem
        output_dir = video_file.parent
        
        # Extract unified audio (mixed tracks)
        if extract_unified:
            unified_output = output_dir / f"{base_name}_audio_unified"
            self.extract_all_audio_unified(video_file, unified_output)
        
        # Extract individual tracks if there are multiple
        if extract_individual and len(audio_tracks) > 1:
            for i, track in enumerate(audio_tracks):
                track_output = output_dir / f"{base_name}_audio_track{i + 1}"
                self.extract_audio_track(video_file, i, track_output)
        
        logger.info(f"Completed processing {video_file.name}")
    
    def process_directory(self) -> None:
        """Process all video files in the specified directory."""
        if not self.check_ffmpeg():
            return
        
        video_files = []
        for ext in self.supported_formats:
            video_files.extend(self.input_directory.glob(f'*{ext}'))
        
        if not video_files:
            logger.warning(f"No video files found in {self.input_directory}")
            return
        
        logger.info(f"Found {len(video_files)} video file(s) to process")
        
        for video_file in video_files:
            try:
                self.process_video_file(video_file)
            except Exception as e:
                logger.error(f"Unexpected error processing {video_file.name}: {e}")
                continue
        
        logger.info("Processing complete")

def main():
    """Main function to run the audio extractor."""
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s - %(levelname)s - %(message)s'
    )
    import argparse
    
    parser = argparse.ArgumentParser(description='Extract audio tracks from video files')
    parser.add_argument(
        'directory',
        nargs='?',
        default='.',
        help='Directory containing video files (default: current directory)'
    )
    parser.add_argument(
        '--gui', '-g',
        action='store_true',
        help='Launch the full GUI application (audio_extractor_gui.py) to choose files manually'
    )

    args = parser.parse_args()

    if args.gui:
        # Route to the full-featured audio_extractor_gui.py (threaded
        # processing, progress bar, log panel) instead of re-implementing an
        # ad-hoc file-picker + completion popup here.
        # Deferred import: audio_extractor_gui imports AudioExtractor from
        # this module, so importing it at module level would be circular.
        import audio_extractor_gui
        audio_extractor_gui.main()
        return

    extractor = AudioExtractor(args.directory)
    extractor.process_directory()

if __name__ == '__main__':
    main()
