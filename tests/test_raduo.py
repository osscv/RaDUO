"""End-to-end tests that need no internet, microphone or API key.

"Speech" here is a row of tones, one pitch per word, and the fake model really
listens to it. A transcript is therefore only right when the audio it was sent
was cut, shifted and joined correctly.

    python -m unittest discover -s tests -v
"""
import array
import csv
import hashlib
import http.server
import json
import math
import os
import shutil
import socketserver
import struct
import sys
import tempfile
import threading
import time
import types
import unittest
import wave
import zipfile
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import radio_dataset as r  # noqa: E402

RATE = r.SAMPLE_RATE
WORD, GAP = 0.36, 0.14                     # seconds: two words per second


def speech(first: int, count: int, level: int = 6000) -> bytes:
    """Words number first..first+count-1, spoken as tones."""
    out = array.array("h")
    for n in range(first, first + count):
        hertz = 300 + 40 * n
        out.extend(int(level * math.sin(2 * math.pi * hertz * i / RATE))
                   for i in range(int(WORD * RATE)))
        out.extend([0] * int(GAP * RATE))
    return out.tobytes()


def silence(seconds: float) -> bytes:
    return bytes(int(seconds * RATE) * 2)


def words(first: int, count: int) -> str:
    return " ".join(f"word{n:02d}" for n in range(first, first + count))


def listen(pcm: bytes) -> list:
    """Recognise the tones: [(word, start, end), ...]."""
    loud = [level > 500 for level in r.frame_levels(pcm)]
    samples = array.array("h")
    samples.frombytes(pcm)
    found, begin = [], None
    for i, on in enumerate(loud + [False]):
        if on and begin is None:
            begin = i
        elif not on and begin is not None:
            if i - begin >= 8:
                lo, hi = (int(x * r.FRAME_SEC * RATE) for x in (begin + 1, i - 1))
                part = samples[lo:hi]
                rising = sum(1 for a, b in zip(part, part[1:]) if a < 0 <= b)
                number = round((rising * RATE / len(part) - 300) / 40)
                found.append((f"word{number:02d}", begin * r.FRAME_SEC,
                              i * r.FRAME_SEC))
            begin = None
    return found


class FakeModels(http.server.BaseHTTPRequestHandler):
    """The model name decides how the fake misbehaves."""
    calls = []

    def log_message(self, *_):
        pass

    def do_POST(self):
        body = self.rfile.read(int(self.headers["Content-Length"]))
        model = body.split(b'name="model"\r\n\r\n')[1].split(b"\r\n")[0].decode()
        pcm = body[body.index(b"RIFF") + 44:]
        pcm = pcm[:pcm.index(b"\r\n--")] if b"\r\n--" in pcm else pcm
        pcm = pcm[:len(pcm) // 2 * 2]
        seconds = len(pcm) / r.BYTES_PER_SEC
        heard = listen(pcm)
        FakeModels.calls.append((model, round(seconds, 1)))
        if model == "broken":
            return self.reply(500, {"error": "overloaded"})
        if model == "slow" and seconds > 12:
            time.sleep(1.5)
        if model.startswith("stops-early"):
            heard = [w for w in heard if w[1] < 8]
        if model == "needs-close-speech" and heard \
                and len(heard) * 0.5 < seconds * 0.5:
            heard = []
        text = " ".join(w[0] for w in heard)
        if model == "different" and text:
            text = "something else entirely was said here"
        answer = {"text": text, "language": "english"}
        if not model.endswith("untimed"):
            answer["words"] = [{"word": w, "start": a, "end": b}
                               for w, a, b in heard]
        return self.reply(200, answer)

    def do_GET(self):
        """A radio station that plays the same words again and again."""
        pcm = speech(0, 16) + silence(1.0)
        self.send_response(200)
        self.send_header("Content-Type", "audio/wav")
        self.end_headers()
        try:
            self.wfile.write(b"RIFF\xff\xff\xff\xffWAVEfmt " + struct.pack(
                "<IHHIIHH", 16, 1, 1, RATE, RATE * 2, 2, 16)
                + b"data\xff\xff\xff\xff")
            while True:
                for i in range(0, len(pcm), RATE):
                    self.wfile.write(pcm[i:i + RATE])
                    time.sleep(0.05)       # ten times faster than real radio
        except OSError:
            pass                           # the listener left

    def reply(self, status, payload):
        data = json.dumps(payload).encode()
        try:
            self.send_response(status)
            self.send_header("Content-Type", "application/json")
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)
        except OSError:
            pass                           # the client timed out on purpose


class Server(socketserver.ThreadingMixIn, http.server.HTTPServer):
    daemon_threads = True


class Case(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        os.environ["no_proxy"] = os.environ["NO_PROXY"] = "127.0.0.1"
        cls.server = Server(("127.0.0.1", 0), FakeModels)
        threading.Thread(target=cls.server.serve_forever, daemon=True).start()
        cls.url = (f"http://127.0.0.1:{cls.server.server_port}"
                   f"/v1/audio/transcriptions")
        r.set_log_level("quiet")

    @classmethod
    def tearDownClass(cls):
        cls.server.shutdown()
        cls.server.server_close()

    def setUp(self):
        FakeModels.calls.clear()
        r.ENDPOINT_HEALTH = r.EndpointHealth()
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)
        self.models = self.dir / "models.json"
        names = ("good", "good-untimed", "stops-early", "stops-early-untimed",
                 "slow", "needs-close-speech", "different", "broken")
        self.models.write_text(json.dumps({"profiles": [
            {"id": n, "label": n, "kind": "openai", "endpoint": self.url,
             "model": n} for n in names]}))

    def tearDown(self):
        self.tmp.cleanup()

    def args(self, *extra, model="good", command="collect"):
        args = r.build_parser().parse_args(
            [command, "--models-file", str(self.models),
             "--outdir", str(self.dir / "data"), *extra])
        args._profiles = r.load_profiles(self.models)
        args._primary_profile = r.profile_by_ref(args._profiles, model)
        r.apply_profile(args, args._primary_profile)
        args._also_profiles = [r.profile_by_ref(args._profiles, x)
                               for x in args.also]
        args._outdir = Path(args.outdir)
        return args

    def clip(self, pcm: bytes) -> Path:
        path = self.dir / "clip.wav"
        r.write_wav(path, pcm)
        return path

    def label(self, pcm, *extra, model="good"):
        with r.requests.Session() as session:
            return r.transcribe_clip(self.clip(pcm),
                                     self.args(*extra, model=model), session)


class Recovery(Case):
    def test_complete_transcript_costs_one_request(self):
        got = self.label(speech(0, 30))
        self.assertEqual(got["text"], words(0, 30))
        self.assertEqual(len(FakeModels.calls), 1)

    def test_files_without_audio_never_reach_a_model(self):
        for name, pcm in (("empty", b""), ("silent", silence(20))):
            with self.subTest(name):
                got = self.label(pcm)
                self.assertEqual(got["transcript_issue"], "no_audio")
        broken = self.dir / "broken.wav"
        broken.write_bytes(b"RIFF")
        self.assertTrue(r.read_clip(broken)[0])
        self.assertEqual(FakeModels.calls, [])

    def test_one_short_sentence_in_a_quiet_clip_is_not_silence(self):
        pcm = silence(60) + speech(3, 4) + silence(60)
        self.assertEqual(self.label(pcm)["text"], words(3, 4))

    def test_few_seconds_of_speech_are_sent_again_on_their_own(self):
        pcm = silence(14) + speech(5, 6) + silence(8)
        got = self.label(pcm, model="needs-close-speech")
        self.assertEqual(got["text"], words(5, 6))
        self.assertEqual(got["recovered"], "trimmed")
        # timings are relative to the whole clip, not to the trimmed piece
        self.assertAlmostEqual(got["words"][0]["start"], 14.0, delta=0.1)

    def test_truncated_transcript_is_finished(self):
        got = self.label(speech(0, 30), model="stops-early")
        self.assertEqual(got["text"], words(0, 30))
        self.assertEqual(got["recovered"], "resumed")
        self.assertAlmostEqual(got["words"][-1]["start"], 14.5, delta=0.1)

    def test_truncation_is_noticed_without_word_timings(self):
        pcm = speech(0, 56)
        got = self.label(pcm, model="stops-early-untimed")
        self.assertEqual(got["recovered"], "split")
        self.assertGreater(len(got["text"]), len(words(0, 16)) * 1.25)

    def test_music_after_the_speech_is_not_a_truncation(self):
        got = self.label(speech(0, 10) + silence(10))
        self.assertEqual(got["text"], words(0, 10))
        self.assertEqual(len(FakeModels.calls), 1)

    def test_request_that_times_out_is_retried_in_halves(self):
        got = self.label(speech(0, 34), "--timeout", "0.7", model="slow")
        self.assertEqual(got["text"], words(0, 34))
        self.assertEqual(got["recovered"], "split")

    def test_recover_off_makes_no_extra_request(self):
        got = self.label(speech(0, 30), "--recover", "off", model="stops-early")
        self.assertEqual(got["text"], words(0, 16))
        self.assertEqual(len(FakeModels.calls), 1)

    def test_chinese_is_joined_without_a_space(self):
        self.assertEqual(r.join_text("\u4f60\u597d", "\u4e16\u754c"),
                         "\u4f60\u597d\u4e16\u754c")
        self.assertEqual(r.join_text("hello", "world"), "hello world")


class SeveralModels(Case):
    def test_every_answer_is_kept_and_agreement_measured(self):
        got = self.label(speech(0, 20), "--also", "good-untimed",
                         "--also", "different")
        self.assertEqual(got["text"], words(0, 20))
        self.assertEqual([e["model"] for e in got["transcripts"]],
                         ["good", "good-untimed", "different"])
        self.assertEqual(got["n_models"], 3)
        self.assertLess(got["model_agreement"], 0.8)

    def test_majority_beats_the_main_model(self):
        got = self.label(speech(0, 20), "--also", "good",
                         "--also", "good-untimed", model="different")
        self.assertEqual(got["text"], words(0, 20))

    def test_main_model_wins_a_tie(self):
        got = self.label(speech(0, 20), "--also", "different")
        self.assertEqual(got["model"], "good")

    def test_half_a_transcript_loses_to_the_whole_one(self):
        got = self.label(speech(0, 30), "--also", "good", "--recover", "off",
                         model="stops-early")
        self.assertEqual(got["text"], words(0, 30))

    def test_one_broken_model_does_not_lose_the_clip(self):
        got = self.label(speech(0, 10), "--also", "good", "--asr-retries", "1",
                         model="broken")
        self.assertEqual(got["text"], words(0, 10))
        self.assertTrue(got["transcripts"][0]["error"])
        self.assertEqual(got["n_models"], 1)

    def test_all_models_broken_is_an_error(self):
        with self.assertRaises(r.ASRFailoverError):
            self.label(speech(0, 10), "--asr-retries", "1", model="broken")


@unittest.skipUnless(shutil.which("ffmpeg"), "needs ffmpeg")
class OwnAudio(Case):
    def import_file(self, pcm, *extra, model="good"):
        source = self.clip(pcm)
        args = self.args("--language", "english", "--name", "Ana", *extra,
                         str(source), model=model, command="import")
        self.assertEqual(r.cmd_import(args), 0)
        return r.dedupe_rows(r.read_manifest(args._outdir / "metadata.jsonl"))

    def test_import_splits_at_pauses_and_labels(self):
        rows = self.import_file(speech(0, 40) + silence(1) + speech(40, 10),
                                "--split-sec", "10")
        self.assertGreater(len(rows), 2)
        self.assertEqual(" ".join(row["text"] for row in rows), words(0, 50))
        self.assertTrue(all(row["duration_sec"] <= 10.01 for row in rows))
        self.assertEqual({row["source"] for row in rows}, {"file"})
        self.assertEqual({row["station_id"] for row in rows}, {"voice_ana"})
        self.assertTrue(all(row["lang_match"] for row in rows))

    def test_multi_adds_models_to_existing_clips(self):
        rows = self.import_file(speech(0, 30), "--split-sec", "30",
                                "--recover", "off",
                                model="stops-early")
        self.assertEqual(rows[0]["text"], words(0, 16))
        args = self.args("--also", "good", command="multi")
        r.cmd_multi(args)
        row = r.dedupe_rows(r.read_manifest(
            args._outdir / "metadata.jsonl"))[0]
        self.assertEqual(row["text"], words(0, 30))
        self.assertEqual(row["asr_model"], "good")
        self.assertEqual(len(row["transcripts"]), 2)
        with (args._outdir / "transcripts.csv").open(
                encoding="utf-8-sig", newline="") as fh:
            used = [line["used"] for line in csv.DictReader(fh)]
        self.assertEqual(used, ["False", "True"])
        FakeModels.calls.clear()
        r.cmd_multi(self.args("--also", "good", command="multi"))
        self.assertEqual(FakeModels.calls, [])      # nothing is paid for twice

    def test_multi_never_replaces_checked_text(self):
        rows = self.import_file(speech(0, 30), "--split-sec", "30",
                                "--recover", "off",
                                model="stops-early")
        out = self.dir / "data"
        r.update_manifest_rows(out, {rows[0]["id"]: {
            "text": "typed by a person", "edited": True, "reviewed": True}})
        r.cmd_multi(self.args("--also", "good", command="multi"))
        row = r.dedupe_rows(r.read_manifest(out / "metadata.jsonl"))[0]
        self.assertEqual(row["text"], "typed by a person")
        self.assertEqual(row["n_models"], 2)

    def test_retry_finishes_cut_off_clips(self):
        rows = self.import_file(speech(0, 30), "--split-sec", "30",
                                "--recover", "off",
                                model="stops-early")
        out = self.dir / "data"
        r.update_manifest_rows(out, {rows[0]["id"]:
                                     {"transcript_issue": "cut_off"}})
        r.cmd_retry(self.args(command="retry"))
        row = r.dedupe_rows(r.read_manifest(out / "metadata.jsonl"))[0]
        self.assertEqual((row["text"], row["transcript_issue"]),
                         (words(0, 30), ""))


class FakeStream:
    """Stands in for ffmpeg's output pipe."""
    def __init__(self, pcm):
        self.pcm, self.at = pcm, 0
        self.stdout = self

    def read(self, n):
        piece = self.pcm[self.at:self.at + n]
        self.at += len(piece)
        return piece


class Pauses(Case):
    def finish(self, stream, *extra):
        args = self.args(*extra)
        state = r.RunState(float("inf"), self.dir)
        rec = r.Recorder(r.own_station(), args, state,
                         r.LengthSampler(), None)
        proc = FakeStream(stream)
        first = rec._read_exact(proc, 5 * r.BYTES_PER_SEC)
        return rec._finish_at_pause(proc, first, 5.0)

    def test_clip_runs_on_to_the_next_pause(self):
        pcm, paused = self.finish(speech(0, 13) + silence(2) + speech(13, 9))
        self.assertTrue(paused)
        self.assertEqual(len(listen(pcm)), 13)

    def test_waiting_is_bounded(self):
        pcm, paused = self.finish(speech(0, 40), "--pause-wait", "2")
        self.assertFalse(paused)
        self.assertAlmostEqual(len(pcm) / r.BYTES_PER_SEC, 7.0, delta=0.11)

    def test_max_sec_is_respected(self):
        pcm, _ = self.finish(speech(0, 40), "--min-sec", "5", "--max-sec", "6")
        self.assertLessEqual(len(pcm) / r.BYTES_PER_SEC, 6.11)


class Training(Case):
    """Which clips a model may learn from, and what the folder looks like."""

    def row(self, name: str, pcm: bytes, text: str, **more) -> dict:
        path = self.dir / "audio" / f"{name}.wav"
        path.parent.mkdir(exist_ok=True)
        with wave.open(str(path), "wb") as f:
            f.setnchannels(1)
            f.setsampwidth(2)
            f.setframerate(RATE)
            f.writeframes(pcm)
        return {"id": name, "audio_path": f"audio/{name}.wav", "text": text,
                "duration_sec": len(pcm) / r.BYTES_PER_SEC, "status": "ok",
                "keep": True, "station_id": "voice_me", "station_name": "Me",
                "station_language": "english", "source": "microphone", **more}

    def test_a_voice_is_never_built_from_radio(self):
        mine = self.row("mine", speech(0, 6), words(0, 6))
        radio = self.row("radio", speech(6, 6), words(6, 6), source="",
                         station_id="kiss_fm")
        pieces, left_out = r.plan_training([mine, radio], self.dir, "tts",
                                           voice="voice_me")
        self.assertEqual([p["row"]["id"] for p in pieces], ["mine"])
        pieces, _ = r.plan_training([mine, radio], self.dir, "stt")
        self.assertEqual(len(pieces), 2)

    def test_long_clips_are_cut_between_words(self):
        pcm = speech(0, 80)                              # 40 seconds
        timed = [{"word": w, "start": a, "end": b} for w, a, b in listen(pcm)]
        (self.dir / "words.json").write_text(json.dumps(timed))
        rows = [self.row("timed", pcm, words(0, 80), words_json="words.json"),
                self.row("untimed", pcm, words(0, 80))]
        pieces, left_out = r.plan_training(rows, self.dir, "stt")
        self.assertGreater(len(pieces), 1)
        self.assertTrue(all(p["row"]["id"] == "timed" for p in pieces))
        self.assertTrue(all(p["end"] - p["start"] <= r.STT_CLIP_SEC
                            for p in pieces))
        self.assertEqual(" ".join(p["text"] for p in pieces), words(0, 80))
        self.assertEqual(sum(left_out.values()), 1)

    def test_only_approved_transcripts(self):
        rows = [self.row("a", speech(0, 6), words(0, 6), reviewed=True),
                self.row("b", speech(0, 6), words(0, 6))]
        pieces, _ = r.plan_training(rows, self.dir, "stt", checked_only=True)
        self.assertEqual([p["row"]["id"] for p in pieces], ["a"])

    def test_the_folder_has_everything_needed_to_train(self):
        rows = [self.row(f"c{n}", speech(n, 8), words(n, 8))
                for n in range(24)]
        for kind in ("stt", "tts"):
            pieces, _ = r.plan_training(rows, self.dir, kind, voice="voice_me")
            folder = self.dir / kind
            done = r.write_training_folder(self.dir, folder, kind, pieces,
                                           azure=True)
            self.assertEqual(sum(done["splits"].values()), 24)
            for name in ("run.py", "train.py", "use.py", "requirements.txt",
                         "README.txt", "start_training.bat"):
                self.assertTrue((folder / name).is_file(), f"{kind}: {name}")
            self.assertTrue(done["azure"])
            for name in done["azure"]:
                if name.endswith(".zip"):
                    with zipfile.ZipFile(folder / name) as z:
                        self.assertIsNone(z.testzip())
        # what a clip says must be what its transcript says
        with open(self.dir / "stt/data/test/metadata.csv", encoding="utf-8",
                  newline="") as f:
            for line in csv.DictReader(f):
                with wave.open(str(self.dir / "stt/data/test"
                                   / line["file_name"])) as clip:
                    heard = listen(clip.readframes(clip.getnframes()))
                self.assertEqual(" ".join(w[0] for w in heard),
                                 line["transcription"]
                                 if "transcription" in line else line["text"])


    def test_to_the_cloud_and_back(self):
        rows = [self.row(f"c{n}", speech(n, 8), words(n, 8))
                for n in range(12)]
        folder = self.dir / "stt"
        r.write_training_folder(self.dir, folder, "stt",
                                r.plan_training(rows, self.dir, "stt")[0])
        (folder / "my-model").mkdir()
        (folder / "my-model" / "config.json").write_text("old")
        with zipfile.ZipFile(r.pack_training_folder(folder)) as z:
            packed = z.namelist()
        self.assertTrue({"pack.json", "train.py", "use.py", "train.jsonl",
                         "requirements.txt"} <= set(packed))
        self.assertFalse([n for n in packed if n.startswith("my-model")])

        back = self.dir / "my-model.zip"
        with zipfile.ZipFile(back, "w") as z:
            for name in ("config.json", "model.safetensors", "run.py",
                         "weights.bin", "../outside.json", "sub/x.json"):
                z.writestr(name, "new")
        done = r.unpack_model(back, folder)
        self.assertEqual({f.name: f.read_text() for f in done.iterdir()},
                         {"config.json": "new", "model.safetensors": "new"})
        self.assertFalse((folder / "outside.json").exists())
        self.assertEqual(len(list(folder.glob("my-model-*"))), 1)
        with zipfile.ZipFile(back, "w") as z:
            z.writestr("holiday.txt", "sun")
        with self.assertRaisesRegex(RuntimeError, "does not contain"):
            r.unpack_model(back, folder)
        self.assertTrue((done / "config.json").exists())

    def test_the_notebook_can_be_read(self):
        book = json.loads((r.training_files() / "RaDUO_training.ipynb")
                          .read_text(encoding="utf-8"))
        for cell in book["cells"]:
            if cell["cell_type"] == "code":
                lines = "".join(cell["source"]).splitlines()
                compile("\n".join(
                    line[:len(line) - len(line.lstrip())] + "pass"
                    if line.lstrip().startswith("!") else line
                    for line in lines), "cell", "exec")


class Shelf(http.server.BaseHTTPRequestHandler):
    """Serves DATA like a download site: whole, or from a given byte on."""
    DATA = bytes(range(256)) * 4000
    asked = []

    def log_message(self, *_):
        pass

    def do_GET(self):
        begin = int((self.headers.get("Range") or "bytes=0-")[6:-1])
        Shelf.asked.append(begin)
        self.send_response(206 if begin else 200)
        self.send_header("Content-Length", str(len(self.DATA) - begin))
        self.end_headers()
        try:
            self.wfile.write(self.DATA[begin:])
        except OSError:
            pass


class Downloads(unittest.TestCase):
    def setUp(self):
        self.dir = Path(tempfile.mkdtemp())
        self.addCleanup(shutil.rmtree, self.dir, True)
        patch = mock.patch.dict(os.environ, RADUO_HOME=str(self.dir))
        patch.start()
        self.addCleanup(patch.stop)
        self.server = Server(("127.0.0.1", 0), Shelf)
        self.addCleanup(self.server.server_close)
        self.addCleanup(self.server.shutdown)
        threading.Thread(target=self.server.serve_forever, daemon=True).start()
        self.url = f"http://127.0.0.1:{self.server.server_address[1]}/"
        self.size = len(Shelf.DATA)
        self.sha = hashlib.sha256(Shelf.DATA).hexdigest()
        Shelf.asked.clear()

    def test_a_stopped_download_continues(self):
        dest, stop = self.dir / "sub" / "file.bin", threading.Event()

        def halfway(done):
            if done > self.size // 2:
                stop.set()

        with self.assertRaises(r.Cancelled):
            r.fetch_file(self.url, dest, self.size, self.sha, halfway, stop)
        self.assertFalse(dest.exists())
        r.fetch_file(self.url, dest, self.size, self.sha)
        self.assertEqual(dest.read_bytes(), Shelf.DATA)
        self.assertGreater(Shelf.asked[1], self.size // 2)
        self.assertEqual([f.name for f in dest.parent.iterdir()], ["file.bin"])

    def test_a_changed_file_is_never_used(self):
        dest = self.dir / "file.bin"
        with self.assertRaisesRegex(RuntimeError, "try again"):
            r.fetch_file(self.url, dest, self.size, "0" * 64)
        self.assertEqual(list(self.dir.iterdir()), [])

    def test_every_download_is_pinned(self):
        files = [f for m in r.LOCAL_MODELS.values() for f in m["files"].values()]
        for size, sha256 in files + [b[1:] for b in r.FFMPEG_BUILDS.values()]:
            self.assertRegex(sha256, "^[0-9a-f]{64}$")
            self.assertGreater(size, 0)
        for model in r.LOCAL_MODELS.values():
            self.assertRegex(model["revision"], "^[0-9a-f]{40}$")

    @unittest.skipIf(os.name == "nt", "uses a shell script")
    def test_ffmpeg_is_unpacked_and_found(self):
        pack = self.dir / "pack.zip"
        with zipfile.ZipFile(pack, "w") as z:
            z.writestr("imageio_ffmpeg/binaries/ffmpeg-test", "#!/bin/sh\n")
        with mock.patch.object(Shelf, "DATA", pack.read_bytes()), \
                mock.patch.object(r, "_FFMPEG_FILES", self.url), \
                mock.patch.object(r, "ffmpeg_build", lambda: (
                    "x", pack.stat().st_size,
                    hashlib.sha256(pack.read_bytes()).hexdigest())):
            found = r.get_ffmpeg()
        with mock.patch.object(r.shutil, "which", lambda name: None):
            self.assertEqual(r.find_ffmpeg(), found)


class FreeModel(Case):
    """The local model with its engine replaced by listen()."""

    def setUp(self):
        super().setUp()
        for patch in (mock.patch.dict(os.environ, RADUO_HOME=str(self.dir)),
                      mock.patch.dict(r._LOCAL_LOADED, clear=True),
                      mock.patch.dict(r.LOCAL_MODELS, {"base": {
                          **r.LOCAL_MODELS["base"], "files": {
                              "model.bin": (4, "")}}})):
            patch.start()
            self.addCleanup(patch.stop)
        self.local = self.args()
        r.apply_profile(self.local, r.local_profile("base"))

    def test_says_what_is_missing(self):
        self.assertIn("downloaded", r.gateway_unusable_reason(self.local))
        folder = r.local_model_dir("base")
        folder.mkdir(parents=True)
        (folder / "model.bin").write_bytes(b"1234")
        with mock.patch.object(r, "local_engine_installed", lambda: False):
            self.assertIn("installed", r.gateway_unusable_reason(self.local))
        with mock.patch.object(r, "local_engine_installed", lambda: True):
            self.assertEqual(r.gateway_unusable_reason(self.local), "")

    @unittest.skipUnless(r.importlib.util.find_spec("numpy"), "needs numpy")
    def test_words_and_language_come_back(self):
        class Whisper:
            supported_languages = ["en", "ms"]

            def __init__(self, folder, **options):
                self.folder = folder

            def transcribe(self, audio, language, **options):
                heard = listen((audio * 32768).astype("int16").tobytes())
                part = types.SimpleNamespace(
                    text=" " + " ".join(w for w, _, _ in heard), words=[
                        types.SimpleNamespace(word=" " + w, start=a, end=b)
                        for w, a, b in heard])
                return iter([part]), types.SimpleNamespace(
                    language=language or "en", language_probability=0.9)

        folder = r.local_model_dir("base")
        folder.mkdir(parents=True)
        (folder / "model.bin").write_bytes(b"1234")
        engine = types.ModuleType("faster_whisper")
        engine.WhisperModel = Whisper
        clip = self.dir / "clip.wav"
        r.write_wav(clip, speech(0, 6))
        with mock.patch.dict(sys.modules, faster_whisper=engine), \
                mock.patch.object(r, "local_engine_installed", lambda: True):
            said = r.transcribe(clip, self.local, None)
        self.assertEqual((said["text"], said["lang"]), (words(0, 6), "en"))
        self.assertEqual(len(said["words"]), 6)
        self.assertEqual(said["model"], "whisper-base")


class ReadAloud(Case):
    def test_text_is_known_and_a_new_take_replaces_the_old(self):
        ana = r.own_station("Ana", "malay")
        pcm, args = silence(2) + speech(0, 4) + silence(3), self.args()
        for _ in range(2):
            r.add_read_sentence(args, pcm, ana, "Selamat pagi.")
        rows = r.dedupe_rows(r.read_manifest(
            Path(args.outdir) / "metadata.jsonl"))
        self.assertEqual([row["keep"] for row in rows], [False, True])
        row = rows[1]
        self.assertEqual((row["text"], row["asr_lang"], row["reviewed"],
                          row["status"]), ("Selamat pagi.", "ms", True, "ok"))
        self.assertAlmostEqual(row["duration_sec"], 2.4, delta=0.3)
        self.assertTrue(r.is_own_voice(row))
        self.assertEqual(r.clip_state(row), "approved")
        self.assertEqual(FakeModels.calls, [])

    def test_bad_takes_are_noticed(self):
        self.assertIn("short", r.take_problem(speech(0, 1)))
        self.assertIn("heard", r.take_problem(silence(4)))
        self.assertIn("loud", r.take_problem(
            struct.pack("<hh", 32767, -32768) * RATE))
        self.assertEqual(r.take_problem(speech(0, 4)), "")

    def test_sentence_files(self):
        path = self.dir / "list.txt"
        for encoding in ("utf-8", "utf-8-sig", "utf-16", "gb18030"):
            path.write_bytes("\u65e9\u4e0a\u597d\u3002\r\n\r\nHello  there.\r\n"
                             "Hello there.\r\n".encode(encoding))
            self.assertEqual(r.read_sentence_file(path),
                             ["\u65e9\u4e0a\u597d\u3002", "Hello there."], encoding)
        for path in r.resource_path("assets/sentences").glob("*.txt"):
            self.assertGreaterEqual(len(r.read_sentence_file(path)), 30)
            self.assertIn(path.stem, r.LANG_EXPECT)


class Listening(unittest.TestCase):
    def test_play_pause_and_jump(self):
        clock, begun = [100.0], []
        player = r.Player()
        self.addCleanup(player.close)
        with mock.patch.object(r.time, "monotonic", lambda: clock[0]), \
                mock.patch.object(player, "_stop"), \
                mock.patch.object(player, "_start", lambda path: begun.append(
                    r._wav_duration(path))):
            player.load(silence(10))
            player.play()
            clock[0] += 3
            self.assertAlmostEqual(player.position, 3)
            player.pause()
            clock[0] += 50
            self.assertAlmostEqual(player.position, 3)
            player.seek(8)
            player.play()
            clock[0] += 5
            self.assertEqual(player.position, 10)
            player.play()                     # at the end it starts again
            self.assertEqual(player.position, 0)
        self.assertEqual([round(x) for x in begun], [10, 2, 10])


class Helpers(unittest.TestCase):
    def test_every_legal_text_is_shipped(self):
        for name in r.LEGAL_FILES:
            self.assertNotEqual(r.legal_text(name), r.DISCLAIMER, name)

    def test_lengths_of_time(self):
        self.assertEqual([r.fmt_time(x) for x in (9, 75, 1800, 3600, 9000)],
                         ["9 s", "1 min 15 s", "30 min", "1 h", "2 h 30 min"])

    def test_microphone_lists(self):
        new = ('[dshow @ 01] "HD Webcam" (video)\n'
               '[dshow @ 01]   Alternative name "@device_pnp"\n'
               '[dshow @ 01] "Microphone (Realtek(R) Audio)" (audio)\n')
        old = ('[dshow @ 01] DirectShow video devices\n[dshow @ 01]  "Cam"\n'
               '[dshow @ 01] DirectShow audio devices\n[dshow @ 01]  "Mic"\n')
        mac = ("[AVFoundation indev @ 0x1] AVFoundation video devices:\n"
               "[AVFoundation indev @ 0x1] [0] FaceTime HD Camera\n"
               "[AVFoundation indev @ 0x1] AVFoundation audio devices:\n"
               "[AVFoundation indev @ 0x1] [0] MacBook Pro Microphone\n")
        pulse = ("Auto-detected sources for pulse:\n"
                 "  alsa_output.pci.monitor [Monitor of Speakers] (none)\n"
                 "* alsa_input.pci-0 [Built-in Mic] (none)\n")
        self.assertEqual([d[0] for d in r.parse_mic_devices(new, "win32")],
                         ["Microphone (Realtek(R) Audio)"])
        self.assertEqual([d[0] for d in r.parse_mic_devices(old, "win32")],
                         ["Mic"])
        self.assertEqual(r.parse_mic_devices(mac, "darwin"),
                         [("0", "MacBook Pro Microphone")])
        self.assertEqual(r.parse_mic_devices(pulse, "linux"),
                         [("alsa_input.pci-0", "Built-in Mic")])

    def test_example_models_do_not_hide_the_built_in_ones(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "models.json"
            path.write_text(json.dumps({"profiles": [
                {"id": "x", "endpoint": "https://example.invalid/v1"}],
                "routes": {"english": "x"}}))
            ids = {p["id"] for p in r.load_profiles(path)}
            self.assertIn("deepgram-nova-3", ids)
            self.assertEqual(r.load_routes(path), {})


if __name__ == "__main__":
    unittest.main()
