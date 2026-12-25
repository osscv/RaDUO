"""Train a speech-to-text model on the clips in this folder.

    python run.py train.py                         fine-tune Whisper small
    python run.py train.py --base openai/whisper-large-v3-turbo
    python run.py train.py --from-scratch          build your own from zero

Fine-tuning starts from a model that already understands speech and teaches it
your accents, names and vocabulary: one to a few hours of checked clips can
help. --from-scratch starts from random weights and learns only from this
folder, which needs hundreds of hours before it is useful.

Interrupted? Run the same command again and it continues where it stopped.
"""
import argparse
import json
import unicodedata
import wave
from pathlib import Path

import jiwer
import numpy as np
import torch
from transformers import (AutoConfig, GenerationConfig, Trainer,
                          TrainingArguments, WhisperForConditionalGeneration,
                          WhisperProcessor)
from transformers.trainer_utils import get_last_checkpoint

HERE = Path(__file__).resolve().parent
NO_SPACES = {"zh", "yue", "ja", "th", "lo", "my", "km"}
# suggested by the Whisper authors: about 40x below the pre-training rate
LEARNING_RATES = {"tiny": 3.75e-5, "base": 2.5e-5, "small": 1.25e-5,
                  "medium": 6.25e-6, "large": 4.4e-6}


def load_rows(name: str) -> list:
    with (HERE / f"{name}.jsonl").open(encoding="utf-8") as fh:
        return [json.loads(line) for line in fh if line.strip()]


def load_audio(row: dict) -> np.ndarray:
    with wave.open(str(HERE / row["audio_filepath"]), "rb") as wav:
        data = wav.readframes(wav.getnframes())
    return np.frombuffer(data, dtype="<i2").astype(np.float32) / 32768


def plain(text: str) -> str:
    """Compare words, not capitals or punctuation."""
    text = "".join(" " if unicodedata.category(c)[0] in "PS" else c
                   for c in text.lower())
    return " ".join(text.split())


class Clips(torch.utils.data.Dataset):
    def __init__(self, rows, processor):
        self.processor = processor
        tok = processor.tokenizer
        self.items = []
        for row in rows:
            head = []
            if self.token("<|transcribe|>") is not None:      # not ".en" models
                language = self.token(f"<|{row['language']}|>")
                if language is None and row["language"] == "yue":
                    language = self.token("<|zh|>")  # only large-v3 knows yue
                if language is None:
                    continue
                head = [language, self.token("<|transcribe|>")]
            ids = (head + [self.token("<|notimestamps|>")]
                   + tok(row["text"], add_special_tokens=False).input_ids
                   + [tok.eos_token_id])
            if len(ids) <= 440:                               # the limit is 448
                self.items.append((row, ids))
        if len(self.items) < len(rows):
            print(f"skipped {len(rows) - len(self.items)} clip(s): transcript "
                  f"too long or language unknown to this model")

    def token(self, name):
        tok = self.processor.tokenizer
        number = tok.convert_tokens_to_ids(name)
        return None if number in (None, tok.unk_token_id) else number

    def __len__(self):
        return len(self.items)

    def __getitem__(self, i):
        row, ids = self.items[i]
        sound = self.processor.feature_extractor(
            load_audio(row), sampling_rate=16000, return_tensors="pt")
        return {"input_features": sound.input_features[0],
                "labels": torch.tensor(ids)}


def collate(batch):
    return {"input_features": torch.stack([b["input_features"] for b in batch]),
            "labels": torch.nn.utils.rnn.pad_sequence(
                [b["labels"] for b in batch], batch_first=True,
                padding_value=-100)}


def error_rate(model, processor, rows, batch: int) -> tuple:
    """Percent of words wrong (characters for Chinese, Japanese, Thai...)."""
    model.eval()
    known = getattr(model.generation_config, "lang_to_id", None) or {}
    wrong = total = 0
    answers = []
    for i in range(0, len(rows), batch):
        part = rows[i:i + batch]
        sound = processor.feature_extractor(
            [load_audio(r) for r in part], sampling_rate=16000,
            return_tensors="pt").input_features.to(model.device, model.dtype)
        options = {}
        if known:
            options = {"task": "transcribe", "language": [
                r["language"] if f"<|{r['language']}|>" in known else "zh"
                for r in part]}
        with torch.no_grad():
            ids = model.generate(sound, max_new_tokens=400, **options)
        for row, text in zip(part, processor.batch_decode(
                ids, skip_special_tokens=True)):
            truth, guess = plain(row["text"]), plain(text)
            answers.append({"audio": row["audio_filepath"],
                            "correct": row["text"], "model": text.strip()})
            if not truth:
                continue
            if row["language"] in NO_SPACES:
                truth, guess = (" ".join(x.replace(" ", ""))
                                for x in (truth, guess))
            out = jiwer.process_words(truth, guess)
            wrong += out.substitutions + out.deletions + out.insertions
            total += len(truth.split())
    return 100 * wrong / max(1, total), answers


def main() -> None:
    p = argparse.ArgumentParser(description=__doc__,
                                formatter_class=argparse.RawTextHelpFormatter)
    p.add_argument("--base", default="openai/whisper-small",
                   help="any Whisper model on huggingface.co, or a folder")
    p.add_argument("--from-scratch", action="store_true",
                   help="same design as --base, but with fresh weights")
    p.add_argument("--epochs", type=float, default=5)
    p.add_argument("--batch", type=int, default=8,
                   help="lower this if the graphics card runs out of memory")
    p.add_argument("--learning-rate", type=float, default=None)
    p.add_argument("--out", default="my-model")
    args = p.parse_args()

    gpu = torch.cuda.is_available()
    print(f"training on {torch.cuda.get_device_name() if gpu else 'the CPU'}")
    if not gpu:
        print("No NVIDIA graphics card was found. Training on a CPU works but "
              "is very slow; --base openai/whisper-tiny is the quickest.")
    processor = WhisperProcessor.from_pretrained(args.base)
    if args.from_scratch:
        model = WhisperForConditionalGeneration(
            AutoConfig.from_pretrained(args.base))
        model.generation_config = GenerationConfig.from_pretrained(args.base)
    else:
        # training needs full precision even if the model is stored in half
        model = WhisperForConditionalGeneration.from_pretrained(
            args.base, dtype=torch.float32)
    model.config.use_cache = False

    train = Clips(load_rows("train"), processor)
    check = Clips(load_rows("validation"), processor)
    test = load_rows("test")
    if (any(r["language"] == "yue" for r in test)
            and "<|yue|>" not in (
                getattr(model.generation_config, "lang_to_id", None) or {})):
        print("Note: this base model has no Cantonese of its own and treats it "
              "as Chinese. --base openai/whisper-large-v3-turbo knows it.")
    print(f"{len(train)} clips to learn from, {len(check)} to check progress, "
          f"{len(test)} kept aside for the final test")
    if not len(train) or not len(check):
        raise SystemExit("Not enough clips: record or check more, then prepare "
                         "this folder again.")
    if gpu:
        model.to("cuda")
    before = None
    if not args.from_scratch:
        before, _ = error_rate(model, processor, test, args.batch)
        print(f"error rate before training: {before:.1f}%")

    rate = args.learning_rate or (5e-4 if args.from_scratch else next(
        (v for k, v in LEARNING_RATES.items() if k in args.base), 1e-5))
    steps = max(1, round(len(train) / args.batch * args.epochs))
    half = gpu and not torch.cuda.is_bf16_supported()
    work = HERE / args.out / "checkpoints"
    trainer = Trainer(
        model=model, train_dataset=train, eval_dataset=check,
        data_collator=collate, args=TrainingArguments(
            output_dir=str(work), num_train_epochs=args.epochs,
            per_device_train_batch_size=args.batch,
            per_device_eval_batch_size=args.batch, learning_rate=rate,
            warmup_steps=max(1, steps // 10), bf16=gpu and not half, fp16=half,
            gradient_checkpointing=gpu, eval_strategy="epoch",
            save_strategy="epoch", save_total_limit=2, logging_steps=10,
            load_best_model_at_end=True, metric_for_best_model="eval_loss",
            prediction_loss_only=True, remove_unused_columns=False,
            report_to="none"))
    trainer.train(resume_from_checkpoint=(
        get_last_checkpoint(str(work)) if work.is_dir() else None))

    model.config.use_cache = True
    model.save_pretrained(HERE / args.out)
    processor.save_pretrained(HERE / args.out)
    after, answers = error_rate(model, processor, test, args.batch)
    (HERE / args.out / "test-results.json").write_text(json.dumps(
        {"base": args.base, "from_scratch": args.from_scratch,
         "train_clips": len(train), "error_rate_before": before,
         "error_rate_after": after, "answers": answers},
        ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"\nFinished. Your model is in {HERE / args.out}")
    print(f"error rate on {len(test)} clips it never saw: "
          + (f"{before:.1f}% -> " if before is not None else "")
          + f"{after:.1f}% (lower is better)")


if __name__ == "__main__":
    main()
