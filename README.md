# VB6 Audio Player Control

A compact VB6 dll exposing a single AudioPlayer class for playing audio files: MP3, WAV, WMA and MIDI,
and the sound of video files such as WMV, MPEG and AVI (without showing the video).

---

## Key points / Philosophy

- Minimal, VB6-friendly class-object API.
- Plays audio directly without a window.
- Uses only native Windows audio support — no bundled codec or transcoding layers.

---

## Supported formats

Files are played through Windows' DirectShow media player (the MCI "mpegvideo" device), which handles the most formats.
If DirectShow cannot open a file, the player falls back to the device Windows chooses from the file extension.

Tested on clean Windows 7 and on Windows 10 and 11: MP3, WAV, WMA, MIDI, and the sound of WMV, MPEG and MPG files.
Other formats depend on the codecs installed on the computer: for example AVI files whose codecs are not installed cannot be played.
MP4, MOV, WebM and MKV are not supported, because Windows' MCI cannot open them.

---

## Requirements

- Visual Basic 6.
- Windows with audio support.

---

## Interface
Class: **AudioPlayer**
- Properties
  - **FileName** (String): Path to a local audio or video file (see Supported formats).
  - **Length** (Long, Read-only): Total length of the open file in milliseconds. 0 when no file is open.
  - **Position** (Long): Current playback position in milliseconds. 0 when no file is open.
    Setting it seeks to the requested position, clamped to 0 – Length. If the file was playing, playback continues from the new position.
  - **Command** (Multimedia_Command datatype): Controls playback. Valid commands: Open, Close, Play, Stop, Pause, Rewind. Give one command at a time.
- Behavior notes
  - Length and Position only work after Command = Open (or Play, which opens the file if needed). Before that they return 0, and setting Position does nothing.
  - Assigning a different FileName closes the file that is open. Open it again, or use Play, which opens it.
  - Play continues from the current position. When the file has finished playing, Play starts again from the beginning.
  - Pause keeps the position; Stop goes back to the beginning. Rewind goes back to the beginning and keeps playing if the file was playing.
  - Video files play their sound only: no video window is shown.

Errors: Open (and Play when it has to open the file) raises error 53 "File not found" if FileName is not an existing file.
If Windows cannot open or play the file (for example an unsupported format), the error number is vbObjectError + the MCI error code, with Windows' description of the error.

---

## License

[MIT License](LICENSE)  
Copyright © Ubehage

---

## Credits

Created by Ubehage  
[GitHub Profile](https://github.com/Ubehage)