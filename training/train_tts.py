"""Train a text-to-speech voice on the recordings in this folder.

    python run.py train.py                    fine-tune SpeechT5 to this voice
    python run.py train.py --from-scratch     build your own from zero

Only build a voice from recordings of yourself, or of somebody who agreed to
it. Tell listeners when a voice is synthetic.

Fine-tuning needs roughly 30 minutes or more of clean speech from one person.
SpeechT5 learned English; other languages work from the sounds in your own
recordings, so they need more. --from-scratch needs many hours.

Interrupted? Run the same command again and it continues where it stopped.
"""
import argparse
import json
import re
import wave
import zipfile
from pathlib import Path

import numpy as np
import torch
from huggingface_hub import hf_hub_download
from transformers import (AutoConfig, SpeechT5ForTextToSpeech,
                          SpeechT5HifiGan, SpeechT5Processor, Trainer,
                          TrainingArguments)
from transformers.trainer_utils import get_last_checkpoint

HERE = Path(__file__).resolve().parent
VOCODER = "microsoft/speecht5_hifigan"


def load_rows(name: str) -> list:
    with (HERE / f"{name}.jsonl").open(encoding="utf-8") as fh:
        return [json.loads(line) for line in fh if line.strip()]


def load_audio(row: dict) -> np.ndarray:
    with wave.open(str(HERE / row["audio_filepath"]), "rb") as wav:
        data = wav.readframes(wav.getnframes())
    return np.frombuffer(data, dtype="<i2").astype(np.float32) / 32768


def save_audio(path: Path, sound: np.ndarray) -> None:
    with wave.open(str(path), "wb") as wav:
        wav.setnchannels(1)
        wav.setsampwidth(2)
        wav.setframerate(16000)
        wav.writeframes((np.clip(sound, -1, 1) * 32767).astype("<i2").tobytes())


def spell(text: str, language: str) -> str:
    """Write Chinese by sound: thousands of characters are too many to learn."""
    if language == "zh":
        from pypinyin import Style, lazy_pinyin
        text = " ".join(lazy_pinyin(text, style=Style.TONE3,
                                    neutral_tone_with_five=True))
    elif language == "yue":
        import ToJyutping
        text = ToJyutping.get_jyutping_text(text)
    for old, new in (("\u2019", "'"), ("\u2018", "'"), ("\u201c", '"'),
                     ("\u201d", '"'), ("\u3002", "."), ("\uff0c", ","),
                     ("\uff1f", "?"), ("\uff01", "!"), ("\u3001", ",")):
        text = text.replace(old, new)
    return re.sub(r"\s+", " ", text).strip()


def public_voices() -> dict:
    """Average voice vector of the seven CMU ARCTIC speakers (MIT licence)."""
    path = hf_hub_download("Matthijs/cmu-arctic-xvectors", "spkrec-xvect.zip",
                           repo_type="dataset")
    found = {}
    with zipfile.ZipFile(path) as archive:
        for name in archive.namelist():
            if name.endswith(".npy"):
                with archive.open(name) as fh:
                    found.setdefault(name.split("_us_")[-1][:3], []).append(
                        np.load(fh, allow_pickle=False).reshape(-1))
    return {who: torch.tensor(np.mean(v, axis=0), dtype=torch.float32)
            for who, v in found.items()}


class Clips(torch.utils.data.Dataset):
    def __init__(self, rows, processor, voice):
        self.processor, self.voice = processor, voice
        self.items = [(row, processor.tokenizer(
            spell(row["text"], row["language"])).input_ids) for row in rows]
        self.items = [x for x in self.items if len(x[1]) <= 600]

    def __len__(self):
        return len(self.items)

    def __getitem__(self, i):
        row, ids = self.items[i]
        mel = self.processor(audio_target=load_audio(row), sampling_rate=16000,
                             return_tensors="pt").input_values[0]
        # the model predicts two frames at a time
        return {"input_ids": torch.tensor(ids),
                "labels": mel[:len(mel) // 2 * 2], "voice": self.voice}


def collate(batch):
    def pad(items, value):
        return torch.nn.utils.rnn.pad_sequence(items, batch_first=True,
                                               padding_value=value)
    texts = [b["input_ids"] for b in batch]
    return {"input_ids": pad(texts, 1),
            "attention_mask": pad([torch.ones_like(t) for t in texts], 0),
            "labels": pad([b["labels"] for b in batch], -100.0),
            "speaker_embeddings": torch.stack([b["voice"] for b in batch])}


def closest_voice(model, processor, rows) -> torch.Tensor:
    """Start from the public voice the model already finds most like yours."""
    model.eval()
    best = (float("inf"), None)
    for vector in public_voices().values():
        data = Clips(rows[:6], processor, vector)
        with torch.no_grad():
            batch = collate([data[i] for i in range(len(data))])
            loss = float(model(**{k: v.to(model.device)
                                  for k, v in batch.items()}).loss)
        if loss < best[0]:
            best = (loss, vector)
    return best[1]


def speak(model, processor, vocoder, voice, text, language) -> np.ndarray:
    model.eval()
    ids = processor.tokenizer(spell(text, language),
                              return_tensors="pt").input_ids[:, :600]
    with torch.no_grad():
        return model.generate_speech(
            ids.to(model.device), voice[None].to(model.device),
            vocoder=vocoder.to(model.device)).float().cpu().numpy()


def main() -> None:
    p = argparse.ArgumentParser(description=__doc__,
                                formatter_class=argparse.RawTextHelpFormatter)
    p.add_argument("--base", default="microsoft/speecht5_tts")
    p.add_argument("--from-scratch", action="store_true",
                   help="same design as --base, but with fresh weights")
    p.add_argument("--steps", type=int, default=4000)
    p.add_argument("--batch", type=int, default=8,
                   help="lower this if the graphics card runs out of memory")
    p.add_argument("--learning-rate", type=float, default=1e-4)
    p.add_argument("--out", default="my-model")
    args = p.parse_args()

    gpu = torch.cuda.is_available()
    print(f"training on {torch.cuda.get_device_name() if gpu else 'the CPU'}")
    if not gpu:
        print("No NVIDIA graphics card was found: expect this to take days "
              "instead of hours.")
    train, check = load_rows("train"), load_rows("validation")
    if not train or not check:
        raise SystemExit("Not enough clips: record more, then prepare this "
                         "folder again.")
    language = train[0]["language"]
    processor = SpeechT5Processor.from_pretrained(args.base)
    processor.tokenizer.normalize = language == "en"     # "12" -> "twelve"
    if args.from_scratch:
        model = SpeechT5ForTextToSpeech(AutoConfig.from_pretrained(args.base))
    else:
        model = SpeechT5ForTextToSpeech.from_pretrained(args.base,
                                                        dtype=torch.float32)
    # letters this language uses that English does not
    letters = {c for row in train for c in spell(row["text"], row["language"])}
    known = processor.tokenizer.get_vocab()
    extra = sorted(c for c in letters if not c.isspace() and c not in known
                   and not (processor.tokenizer.normalize and c.isdigit()))
    if extra:
        print(f"teaching it {len(extra)} new letters: {''.join(extra)[:60]}")
        processor.tokenizer.add_tokens(extra)
        model.resize_token_embeddings(len(processor.tokenizer))
    if gpu:
        model.to("cuda")

    out = HERE / args.out
    out.mkdir(exist_ok=True)
    vocoder = SpeechT5HifiGan.from_pretrained(VOCODER)
    saved = out / "voice.npy"
    if saved.exists():
        voice = torch.tensor(np.load(saved))
    else:
        voice = closest_voice(model, processor, train)
        np.save(saved, voice.numpy())
    samples = check[:3]

    def record_samples(name):
        for i, row in enumerate(samples, 1):
            save_audio(out / f"sample{i}-{name}.wav",
                       speak(model, processor, vocoder, voice, row["text"],
                             row["language"]))

    if not args.from_scratch and not (out / "sample1-before.wav").exists():
        record_samples("before")

    model.config.use_cache = False
    half = gpu and not torch.cuda.is_bf16_supported()
    every = max(1, min(500, args.steps // 4))
    work = out / "checkpoints"
    print(f"{len(train)} clips to learn from, {len(check)} to check progress")
    trainer = Trainer(
        model=model, train_dataset=Clips(train, processor, voice),
        eval_dataset=Clips(check, processor, voice), data_collator=collate,
        args=TrainingArguments(
            output_dir=str(work), max_steps=args.steps,
            per_device_train_batch_size=args.batch,
            per_device_eval_batch_size=args.batch,
            learning_rate=args.learning_rate,
            warmup_steps=max(1, args.steps // 10), bf16=gpu and not half,
            fp16=half, eval_strategy="steps", eval_steps=every,
            save_strategy="steps", save_steps=every, save_total_limit=2,
            logging_steps=min(25, every), load_best_model_at_end=True,
            metric_for_best_model="eval_loss", prediction_loss_only=True,
            label_names=["labels"], remove_unused_columns=False,
            report_to="none"))
    trainer.train(resume_from_checkpoint=(
        get_last_checkpoint(str(work)) if work.is_dir() else None))

    model.config.use_cache = True
    model.save_pretrained(out)
    processor.save_pretrained(out)
    (out / "language.txt").write_text(language, encoding="utf-8")
    record_samples("after")
    print(f"\nFinished. Your voice is in {out}\nListen to sample1-after.wav "
          f"there, and make it say something with use_model.")


if __name__ == "__main__":
    main()
