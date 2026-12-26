<div align="center">

![RaDUO: record radio or your own voice, transcribe it with several models, and train your own speech model](docs/images/banner.png)

[![Build](https://github.com/osscv/RaDUO/actions/workflows/build.yml/badge.svg?branch=main)](https://github.com/osscv/RaDUO/actions/workflows/build.yml)
![Version 6.8](https://img.shields.io/badge/version-6.8-0f766e)
![Python 3.10 or newer](https://img.shields.io/badge/python-3.10%2B-3776ab?logo=python&logoColor=white)
![Windows, macOS, Linux](https://img.shields.io/badge/runs%20on-Windows%20%7C%20macOS%20%7C%20Linux-555)

**[Download for Windows](#windows-no-python-needed)** &nbsp;·&nbsp;
[Quick start](#quick-start) &nbsp;·&nbsp;
[Tour](#tour) &nbsp;·&nbsp;
[Train a model](#train-your-own-model) &nbsp;·&nbsp;
[Command line](#command-line) &nbsp;·&nbsp;
[Terms](#legal)

</div>

RaDUO (Radio Dataset Utility and Organizer) builds speech datasets. It records live radio, your microphone or files you already have, cuts the audio into clips at natural pauses, transcribes them for free on your own computer or with the services you choose, and lets you check the result. The finished dataset can train a speech-to-text model or a voice of your own, from the same window.

<picture>
  <source media="(prefers-color-scheme: light)" srcset="docs/images/home-light.png">
  <img alt="RaDUO's overview page: recorded audio, clips by status, usable audio by language and a list of clips to check" src="docs/images/home.png">
</picture>

<sub>Recordings and transcripts in the screenshots are invented examples. The program has dark and light colours; you switch with one click.</sub>

## What it does

- **Records many stations at once.** 299 stations in 20 countries are included, and you can search for more or add your own.
- **Records you.** Speak freely, read sentences aloud, or import audio and video files.
- **Transcribes for free.** A Whisper model runs on your computer, with no account, key or cost, and your audio stays with you.
- **Asks several models about the same clip.** ElevenLabs, Deepgram, OpenRouter, RevoLab, Inworld, Telnyx or your own server. Every answer is kept, and the one most models agree on is used.
- **Repairs bad transcripts.** Silent files, empty answers and sentences cut off by a timeout are detected and retried, or marked for you.
- **Makes checking quick.** The player shows the sound and marks each word as it is spoken. Space plays, Enter approves. Sort, search, filter, and change many clips at once.
- **Shows what is missing.** Charts tell you which languages, countries or stations have too little usable audio.
- **Trains models.** Fine-tune Whisper, build speech-to-text from zero, or create a voice from your own recordings. No graphics card? Train for free on Google Colab.
- **Exports** to Excel, CSV, JSONL and the Hugging Face `audiofolder` layout, plus upload files for Azure Custom Speech.

```mermaid
flowchart LR
    A[Live radio] --> D[Clips cut at pauses]
    B[Your microphone] --> D
    C[Audio and video files] --> D
    D --> E[One or more<br>speech-to-text models]
    E --> F[Repair, compare,<br>mark doubtful clips]
    F --> G[You check<br>and approve]
    G --> H[Excel, CSV,<br>JSONL]
    G --> I[Train your own<br>STT or TTS model]
```

## Quick start

### Windows, no Python needed

1. Open [Releases](https://github.com/osscv/RaDUO/releases) and download `RaDUO-windows.zip` (about 70 MB).
2. Unzip it and double-click `RaDUO.exe`.
3. The first page shows what is still missing. Press **Install FFmpeg** and **Get the free model**, and you are ready. No account, key or administrator rights are needed.

The program is not signed, so Windows may show a warning the first time. Choose **More info**, then **Run anyway**.

If the newest release does not have that file yet, or you want the latest build, open the latest run on the [Actions page](https://github.com/osscv/RaDUO/actions/workflows/build.yml?query=branch%3Amain) and download `RaDUO-windows` under Artifacts. GitHub asks you to sign in for that.

### With Python

You need [Python 3.10 or newer](https://www.python.org/downloads/). [Download the code](https://github.com/osscv/RaDUO/archive/refs/heads/main.zip) or clone it:

```bash
git clone https://github.com/osscv/RaDUO.git
```

Then start it. The first start sets everything up, and the first page gets FFmpeg and the free model with one click each.

| System | Start |
| --- | --- |
| Windows | double-click `start.bat` |
| macOS, Linux | run `./start.sh` in the folder |

<details>
<summary>Prefer to install by hand?</summary>

```bash
pip install -r requirements.txt
```

```bash
python radio_dataset.py
```

RaDUO needs only two packages, `requests` and `openpyxl`. The free model adds `faster-whisper` when you download it. On Debian and Ubuntu, the window needs one more thing:

```bash
sudo apt install python3-tk python3-venv
```

FFmpeg is a separate program. If you already have it, RaDUO uses yours.

</details>

### Your first dataset

1. **Get a model.** On *Models*, press **Get the free model**, or add the API key of any service below.
2. **Record.** On *Radio*, tick a few stations and press **Start recording**, or open *My voice* and press **Record**.
3. **Check.** On *Transcripts*, press Space to listen, correct what is wrong and press Enter to approve.
4. **Use it.** On *Dataset*, press **Export now**, or open *Train a model*.

## Tour

<table>
<tr>
<td width="50%"><img src="docs/images/radio.png" alt="Choosing stations, clip length and models"><br><b>Radio, set up.</b> Pick stations one by one, or by language, country, region or type.</td>
<td width="50%"><img src="docs/images/live.png" alt="Eight stations being recorded at the same time"><br><b>Radio, live.</b> See what every station is doing while clips are transcribed.</td>
</tr>
<tr>
<td><img src="docs/images/voice.png" alt="Reading a sentence aloud to record it"><br><b>My voice.</b> Speak freely, or read sentences whose text is already right. Import files with the button at the top.</td>
<td><picture><source media="(prefers-color-scheme: light)" srcset="docs/images/transcripts-light.png"><img src="docs/images/transcripts.png" alt="The list of transcripts, with a player and an editor below it"></picture><br><b>Transcripts.</b> Click the sound to hear that part. The word being spoken is marked in the text.</td>
</tr>
<tr>
<td><img src="docs/images/dataset.png" alt="Usable audio per language, compared with an even share"><br><b>Dataset.</b> How much there is and how well it is balanced.</td>
<td><img src="docs/images/train.png" alt="Options for training a model"><br><b>Train a model.</b> Choose what to build, press start and follow the progress.</td>
</tr>
<tr>
<td><img src="docs/images/models.png" alt="The list of speech-to-text models"><br><b>Models.</b> The free model and online services, backups if one fails, and a different model per language.</td>
<td><img src="docs/images/stations.png" alt="The list of radio stations"><br><b>Stations.</b> Find, add, test and switch stations on or off.</td>
</tr>
</table>

## The free model

Press **Get the free model** on the first page or on *Models* and choose a size. RaDUO downloads [Whisper](https://github.com/openai/whisper), OpenAI's open speech-to-text model, once. After that it works without internet.

| Size | Download | Speed, measured | Good for |
| --- | ---: | --- | --- |
| Quick | 148 MB | 9 times real time | A first try, clear speech |
| Balanced | 486 MB | 3.5 times real time | Most people |
| Accurate | 1.6 GB | 1.5 times real time | Difficult audio, and the only one that knows Cantonese |

<sub>Measured with a 15-second clip on 4 processor cores, without a graphics card. Very short clips take relatively longer.</sub>

When you record several stations at once, clips wait in a queue and are transcribed after the recording. An online service is faster for large amounts, and you can use both together.

## Several models for the same clip

One model can be confidently wrong. Ask two or three and the mistakes stand out.

![Three models heard the same clip; one heard "eleven" instead of "seven"](docs/images/compare.png)

On *Radio*, choose extra models under **Ask more models about the same clip**. For clips you already have, use **Ask more models** on *Dataset*, or select them on *Transcripts* and open **Bulk actions**.

- Every answer is saved with the clip and in `transcripts.csv`.
- The answer most models agree on becomes the transcript. Your main model wins a tie.
- Clips with little agreement are listed under **Models disagree**.
- Text you corrected or approved is never replaced.
- Each extra online model is one more request per clip, and the provider charges for it. The free model costs nothing.

### Services that are ready to use

| Service | Profile | Key variable |
| --- | --- | --- |
| [ElevenLabs](https://elevenlabs.io) Scribe | `elevenlabs-scribe` | `ELEVENLABS_API_KEY` |
| [Deepgram](https://deepgram.com) Nova-3 | `deepgram-nova-3` | `DEEPGRAM_API_KEY` |
| [OpenRouter](https://openrouter.ai) Whisper large v3 and others | `openrouter-whisper` | `OPENROUTER_API_KEY` |
| [RevoLab](https://revolab.ai) Aisyah 1.0 Pro | `revolab-aisyah-pro` | `REVOLAB_API_KEY` |
| [Inworld](https://inworld.ai) STT 1 | `inworld-stt-1` | `INWORLD_API_KEY` |
| [Telnyx](https://telnyx.com) Whisper large v3 turbo | `telnyx-whisper` | `TELNYX_API_KEY` |

**Your own server**, for example Qwen3-ASR or Whisper, works too if it accepts OpenAI's `/v1/audio/transcriptions` request: press **Add model** and enter its address and model name, or use `--api` and `--model` on the command line. A model you trained with RaDUO is added the same way, by itself.

## Empty, short and cut-off clips

| What happens | What RaDUO does |
| --- | --- |
| The file is broken or silent | Marks it *no audio* before a request is sent, so it costs nothing |
| People speak, but the answer is empty | Sends only the spoken part again |
| The transcript stops while people are still talking | Sends the rest and joins the two parts |
| The request times out | Sends the clip in two halves |
| A clip would end in the middle of a word | Records on for a moment until there is a pause |
| Nothing helps | Marks the clip, so you find it under **Needs checking** |

To repair older clips, press **Fix failed, empty and cut-off clips** on *Dataset*.

## Train your own model

Open *Train a model*, choose what to build and press **Start training**. **New to this? The [step-by-step guide](docs/TRAINING.md) explains everything in plain words.**

| | Speech to text | Text to speech |
| --- | --- | --- |
| What you get | A model that writes down speech like yours | A voice that sounds like you |
| Starts from | Whisper (tiny to large), or zero | SpeechT5 |
| Learns from | Radio, your voice and imported files | Only your own recordings |
| Audio to aim for | More than 1 hour; much more from zero | More than 30 minutes, one speaker |
| Afterwards | Press **Use my model**; it appears under *Models* | Press **Use my model** and type a sentence |

- **Which clips are used.** Clips marked as doubtful, excluded or repeated are left out. You can limit training to transcripts you approved.
- **What it needs.** Python 3.10 or newer, also with the Windows program. The first training downloads 2 to 6 GB. An NVIDIA graphics card is strongly recommended.
- **No graphics card?** Press **More ways to train** and choose **Train for free on Google Colab**. RaDUO packs your clips, and a [ready-made notebook](https://colab.research.google.com/github/osscv/RaDUO/blob/main/training/RaDUO_training.ipynb) does the rest.
- **The best clips** are sentences you read aloud on *My voice*: their text is right from the start.
- **Prefer Azure?** Tick **Also make upload files for Azure** to get ZIP files for [Custom Speech](https://learn.microsoft.com/azure/ai-services/speech-service/custom-speech-overview) or custom voice.
- **Fine-tuning or from zero?** Fine-tuning is right for almost everyone. From zero needs very large amounts of audio before it is useful.

RaDUO never builds a voice from radio recordings, and asks you to confirm that the speaker has agreed.

## Command line

Everything also works without the window. With the Windows program, write `raduo-cli.exe` instead of `python radio_dataset.py`.

```bash
python radio_dataset.py collect --only malay --hours 2 --also deepgram-nova-3
```

| Command | What it does |
| --- | --- |
| `gui` | Open the window (also without a command) |
| `get-ffmpeg`, `get-model small` | Download FFmpeg and the free model |
| `probe` | Check which stations can be reached |
| `collect --hours 10` | Record and transcribe radio |
| `record --name Ana --language english` | Record your microphone |
| `import talk.mp3 --backend local --model small` | Add audio or video files, here with the free model |
| `multi --also deepgram-nova-3 --sample 50` | Ask another model about clips you have |
| `retry` | Fix failed, empty and cut-off clips |
| `stats` | Show how much there is per language, country and station |
| `export` | Rebuild the Excel and CSV files |
| `prepare stt`, `train stt`, `use-model stt` | Train and run a speech-to-text model (`prepare stt --zip` for Google Colab) |
| `prepare tts`, `train tts`, `use-model tts "Hello"` | Train and use your voice |
| `discover` | Find new stations on radio-browser.info |
| `cleanup`, `purge` | Preview and remove unusable audio or rows |
| `guide` | Print the complete manual |

Add `--help` to a command for its options. Keys are best kept in environment variables.

macOS and Linux:

```bash
export OPENROUTER_API_KEY="your-key"
```

Windows PowerShell:

```powershell
$env:OPENROUTER_API_KEY = "your-key"
```

## The dataset

```text
dataset/
├── audio/<station>/*.wav     clips, 16 kHz mono
├── metadata.jsonl            one line per clip; everything else is made from it
├── metadata.csv              for training, Hugging Face audiofolder layout
├── dataset.xlsx              workbook with a balance sheet
├── dataset_readable.csv      easy to read
├── transcripts.csv           every model's answer
├── word_timings/*.json       start and end of each word, if the model gives them
└── training/                 training folders
```

<details>
<summary>The most useful fields</summary>

| Field | Meaning |
| --- | --- |
| `text` | The transcript |
| `status`, `keep`, `reviewed` | Transcribed or failed, usable or not, approved by you |
| `audio_path`, `duration_sec` | The file and its length |
| `station_name`, `station_language`, `country`, `region`, `category` | Where it comes from |
| `asr_lang`, `lang_match` | The language that was heard, and whether it fits the station |
| `transcript_issue` | `no_audio`, `no_speech` or `cut_off`, if something is wrong |
| `n_models`, `model_agreement`, `transcripts` | How many models answered, how much they agree (0 to 1), all answers |
| `dbfs`, `peak`, `voiced_ratio`, `clipping_ratio` | Loudness and audio quality |

A small invented sample is in [`dataset/sample`](dataset/sample/README.md).

</details>

### Stations that are included

| Language | Stations | | Region | Stations |
| --- | ---: | --- | --- | ---: |
| English | 108 | | Southeast Asia | 96 |
| Mandarin | 63 | | Greater China | 88 |
| Indonesian | 40 | | Europe | 55 |
| Cantonese | 38 | | North America | 26 |
| Malay | 29 | | Oceania | 21 |
| Other or unknown | 21 | | Other or unknown | 13 |

Stream addresses change. Press **Test streams** on *Stations* before a long recording.

## For developers

```text
radio_dataset.py      the whole program
training/             scripts for training folders, and the Colab notebook
assets/sentences/     sentences to read aloud; add a file to add a language
source/               station list and model settings
packaging/            builds the Windows program
tests/                need no internet, microphone or API key
```

```bash
python -m unittest discover -s tests
```

Every push runs the tests and builds the Windows program. To publish a new version, change `APP_VERSION` in `radio_dataset.py`, describe it in [CHANGELOG.md](CHANGELOG.md) and push to `main`. When the tests pass, it appears under Releases with the Windows program.

<details>
<summary>Before you publish a dataset or your own copy</summary>

1. Replace every API key that was ever in a file, screenshot, commit or log. Deleting it from the newest version does not remove it from the history.
2. Keep real keys out of `source/models.json`. The one in this repository has placeholders only.
3. Share recordings and transcripts only if you have the right to. `.gitignore` keeps `dataset/` out of Git for that reason.

</details>

## Legal

RaDUO is for learning and research and comes without warranty. Radio programmes, music and their transcripts usually belong to someone else: you need the right to record, share or train on what you use. Tell people before you record them. The included stations are public addresses and not partners of this project.

RaDUO has no server and no analytics. With the free model your audio stays on your computer; otherwise it goes only to the services you choose.

**[Disclaimer](DISCLAIMER.md)** &nbsp;·&nbsp; **[Terms of Use](TERMS.md)** &nbsp;·&nbsp; **[Privacy Policy](PRIVACY.md)**

## Credits

Made by **Davon Khoo** (KHOO LAY YANG) &nbsp;·&nbsp; [www.dkly.net](https://www.dkly.net) &nbsp;·&nbsp; [Project page](https://www.dkly.net/projects/9)

Thanks to the [LINUX DO](https://linux.do/) community for an open and friendly place to talk about technology.
