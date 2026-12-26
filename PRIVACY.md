# Privacy Policy

*Last updated: 26 December 2026*

**In short:** RaDUO runs on your computer. There is no RaDUO account and no RaDUO server, and it contains no analytics, advertising or tracking. The author never receives your recordings, transcripts or keys. With the free model, your audio stays on your computer. Otherwise it is sent only to the speech-to-text services *you* choose.

## What is stored on your computer

- **Recordings, transcripts and exports**, including your own voice and files you import: in the `dataset` folder.
- **Training folders and trained models**: in `dataset/training`. A trained voice is personal too. Treat it like a recording.
- **Stations, models and language rules**: in the `source` folder.
- **API keys**, only if you say yes when asked: as readable text in `source/models.json`. Naming an environment variable instead keeps the key out of that file.
- **Downloads**, the free model and FFmpeg: in your user folder, on Windows `%LOCALAPPDATA%\RaDUO`. They contain nothing about you.
- **Window choices**, such as the colours and the speaker name: in `source/settings.json`.
- **Key usage**: counters in `source/key_usage.json`, with a short fingerprint of each key and never the key itself.

Nothing is encrypted by RaDUO. Anyone who can open these files can read them.

## What is sent, and to whom

| When | What is sent | To |
| --- | --- | --- |
| A clip is transcribed with the free model | Nothing | Nobody |
| A clip is transcribed with an online service | The audio, your API key and the model name | The speech-to-text service you selected, any fallback you set, and every extra model you ticked |
| You record or test a station | A normal listening request with your IP address | That station's streaming server |
| You use "Find stations" | Your search words and IP address | radio-browser.info |
| You start a training | Download requests with your IP address | PyPI, PyTorch and Hugging Face |
| You download the free model | Download requests with your IP address | Hugging Face, and PyPI if you use the Python version |
| You let RaDUO install FFmpeg | A download request with your IP address | PyPI (files.pythonhosted.org) |
| You train on Google Colab | The clips, transcripts and speaker names in the file you upload | Google, in your own Google account |
| You open a web link | A normal page visit | That website |

Training itself runs on the computer where you start it. Your trained speech-to-text model answers only on that computer. Files made for Azure or Google Colab stay on your computer until you upload them yourself.

## Speech-to-text services

Each service has its own privacy policy. It may keep your audio for a while, use it to improve its models, or process it in another country. Read its policy before you send private recordings. To keep all audio on your computer, use the free model or one you trained yourself, and no online service next to it.

## Other people's voices

A voice recording is personal data in many countries, and a voice print can be especially protected. If you record others, you decide why and how their data is used, so you are the one who has to inform them, ask for permission where needed, and answer their requests.

## Deleting your data

- One clip: exclude it, then use "Clean up" on the Dataset page to delete its audio.
- Everything: delete the `dataset` folder.
- Downloads: delete the RaDUO folder in your user folder.
- Keys: remove them on the API keys page, and revoke them with the provider if someone else may have seen them.

Copies held by a speech-to-text service have to be deleted there.

## Before you publish your copy

If you share your RaDUO folder or push it to GitHub, first check `source/models.json` for API keys and leave out the `dataset` folder.

## Changes and questions

This policy can change with new versions; the date at the top shows the latest change. For questions, open an issue in the RaDUO repository or use the contact details at [www.dkly.net](https://www.dkly.net).
