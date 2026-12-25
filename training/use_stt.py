"""Use the model you trained.

    python run.py use.py recording.wav     print the transcript
    python run.py use.py                   serve it to RaDUO and other apps

Served, it answers like OpenAI's API at
http://127.0.0.1:8009/v1/audio/transcriptions and only on this computer.
"""
import argparse
import http.server
import io
import json
import threading
import wave
from email.parser import BytesParser
from pathlib import Path

import numpy as np
import torch
from transformers import pipeline

HERE = Path(__file__).resolve().parent


def read_wav(data: bytes) -> dict:
    with wave.open(io.BytesIO(data), "rb") as wav:
        if wav.getsampwidth() != 2:
            raise ValueError("send a 16-bit WAV file")
        sound = np.frombuffer(wav.readframes(wav.getnframes()), dtype="<i2")
        sound = sound.reshape(-1, wav.getnchannels()).mean(axis=1) / 32768
        return {"raw": sound.astype(np.float32),
                "sampling_rate": wav.getframerate()}


def main() -> None:
    p = argparse.ArgumentParser(description=__doc__,
                                formatter_class=argparse.RawTextHelpFormatter)
    p.add_argument("files", nargs="*")
    p.add_argument("--model", default=str(HERE / "my-model"))
    p.add_argument("--port", type=int, default=8009)
    args = p.parse_args()
    if not Path(args.model).is_dir():
        raise SystemExit("There is no trained model here yet. Run "
                         "start_training first.")
    gpu = torch.cuda.is_available()
    model = pipeline("automatic-speech-recognition", model=args.model,
                     chunk_length_s=30, device=0 if gpu else -1,
                     dtype=torch.float16 if gpu else torch.float32)
    busy = threading.Lock()

    def transcribe(data: bytes) -> str:
        with busy:
            return model(read_wav(data))["text"].strip()

    if args.files:
        for name in args.files:
            print(f"{name}: {transcribe(Path(name).read_bytes())}")
        return

    class Handler(http.server.BaseHTTPRequestHandler):
        def log_message(self, *_):
            pass

        def do_POST(self):
            try:
                body = self.rfile.read(int(self.headers["Content-Length"]))
                form = BytesParser().parsebytes(
                    b"Content-Type: " + self.headers["Content-Type"].encode()
                    + b"\r\n\r\n" + body)
                part = next(x for x in form.get_payload()
                            if x.get_param("name", header="content-disposition")
                            == "file")
                text = transcribe(part.get_payload(decode=True))
                self.reply(200, {"text": text})
                print(text, flush=True)
            except Exception as exc:                       # noqa: BLE001
                self.reply(400, {"error": f"{type(exc).__name__}: {exc}"})

        def reply(self, status, answer):
            data = json.dumps(answer, ensure_ascii=False).encode("utf-8")
            self.send_response(status)
            self.send_header("Content-Type", "application/json")
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)

    server = http.server.ThreadingHTTPServer(("127.0.0.1", args.port), Handler)
    print(f"your model is ready at http://127.0.0.1:{args.port}/v1 "
          f"- keep this window open", flush=True)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
