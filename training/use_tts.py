"""Make your trained voice say something.

    python run.py use.py "Good morning, this is my voice."
    python run.py use.py --file script.txt --out speech.wav

Please tell listeners that the voice is synthetic.
"""
import argparse
import re
from pathlib import Path

import numpy as np
import torch
from transformers import (SpeechT5ForTextToSpeech, SpeechT5HifiGan,
                          SpeechT5Processor)

from train import HERE, VOCODER, save_audio, speak


def main() -> None:
    p = argparse.ArgumentParser(description=__doc__,
                                formatter_class=argparse.RawTextHelpFormatter)
    p.add_argument("text", nargs="*")
    p.add_argument("--file", type=Path, help="read the text from this file")
    p.add_argument("--out", type=Path, default=HERE / "speech.wav")
    p.add_argument("--model", type=Path, default=HERE / "my-model")
    args = p.parse_args()
    if not (args.model / "language.txt").exists():
        raise SystemExit("There is no trained voice here yet. Run "
                         "start_training first.")
    text = (args.file.read_text(encoding="utf-8") if args.file
            else " ".join(args.text) or input("What should it say? "))
    language = (args.model / "language.txt").read_text(encoding="utf-8")
    processor = SpeechT5Processor.from_pretrained(args.model)
    model = SpeechT5ForTextToSpeech.from_pretrained(args.model)
    model.to("cuda" if torch.cuda.is_available() else "cpu")
    vocoder = SpeechT5HifiGan.from_pretrained(VOCODER)
    voice = torch.tensor(np.load(args.model / "voice.npy"))
    pieces = []
    # one sentence at a time: long texts drift
    for part in re.findall(r"[^.!?\u3002\uff01\uff1f\n]+[.!?\u3002\uff01\uff1f]*",
                           text):
        if part.strip():
            pieces += [speak(model, processor, vocoder, voice, part.strip(),
                             language), np.zeros(4000, dtype=np.float32)]
    if not pieces:
        raise SystemExit("Nothing to say.")
    save_audio(args.out, np.concatenate(pieces))
    print(f"saved {args.out}")


if __name__ == "__main__":
    main()
