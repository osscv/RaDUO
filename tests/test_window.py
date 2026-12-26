"""Drive the real window with a fake microphone, station and models.

Needs a display and tkinter; it is skipped without them. On a server:

    xvfb-run -a python -m unittest tests.test_window
"""
import os
import sys
import time
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_raduo import (Case, FakeModels, listen, r, silence,  # noqa: E402
                        speech, words)

try:
    import tkinter
    from tkinter import filedialog, messagebox, simpledialog
    tkinter.Tk().destroy()
    problem = "" if r.find_ffmpeg() else "ffmpeg is missing"
except Exception as exc:                                    # noqa: BLE001
    problem = f"no window can be opened: {exc}"


@unittest.skipIf(problem or os.name == "nt", problem or "uses a shell script")
class Window(Case):
    def setUp(self):
        super().setUp()
        base = self.url.rsplit("/v1/", 1)[0]
        stations = self.dir / "stations.json"
        stations.write_text(r.json.dumps({"stations": [
            {"id": f"radio{n}", "name": f"Radio {n}", "url": f"{base}/{n}.wav",
             "language": "english", "country": "Testland", "category": "news"}
            for n in (1, 2)]}))
        # a "microphone": ffmpeg that opens a file whatever input is asked for
        take = self.dir / "take.wav"
        r.write_wav(take, speech(0, 12) + silence(20))
        mic = self.dir / "ffmpeg"
        mic.write_text(f"""#!/bin/sh
case "$*" in
*-sources*) echo "* mic1 [Test microphone]"; exit 0;;
*"-f pulse"*) exec {r.find_ffmpeg()} -nostdin -loglevel error -re -i {take} \
-ac 1 -ar 16000 -f s16le - ;;
*) exec {r.find_ffmpeg()} "$@";;
esac
""")
        mic.chmod(0o755)
        self.said = []

        def answer(kind, result):
            def box(title, text="", **_):
                self.said.append(f"{kind}: {title} {text}")
                return result
            return box

        for name, result in (("showinfo", None), ("showwarning", None),
                             ("showerror", None), ("askyesno", True),
                             ("askokcancel", True), ("askyesnocancel", False)):
            patch = mock.patch.object(messagebox, name, answer(name, result))
            patch.start()
            self.addCleanup(patch.stop)
        args = r.build_parser().parse_args([
            "gui", "--config", str(stations), "--models-file", str(self.models),
            "--outdir", str(self.dir / "data"), "--ffmpeg", str(mic)])
        args._profiles = r.load_profiles(self.models)
        args._profile_id, args._route_table = "good", {}
        self.app = r.RadioDatasetApp(args)
        self.app.root.update()

    def tearDown(self):
        if not self.app._closing:
            self.app._shutdown()
        super().tearDown()

    def wait(self, ready, seconds=20):
        """Let the window work until ready() is true."""
        end = time.monotonic() + seconds
        while not ready():
            self.assertLess(time.monotonic(), end, f"too slow; {self.said}")
            self.app.root.update()
            time.sleep(0.02)

    def rows(self):
        return r.dedupe_rows(r.read_manifest(
            self.dir / "data" / "metadata.jsonl"))

    def test_every_page_opens(self):
        for key in self.app.nb.pages:
            self.app.nb.select(key)
            self.app.root.update()
        self.assertEqual(self.said, [])

    def test_colours_can_be_switched_and_are_remembered(self):
        app = self.app
        before = app.detail_text.cget("background")
        app.switch_theme()
        self.assertNotEqual(app.detail_text.cget("background"), before)
        saved = r.json.loads((self.dir / "settings.json").read_text())
        self.assertEqual(saved["theme"], app.look.name)
        for key in app.nb.pages:
            app.nb.select(key)
            app.root.update()

    def test_find_sort_and_change_many_clips(self):
        app = self.app
        out = self.dir / "data"
        (out / "audio").mkdir(parents=True)
        rows = [{"id": f"c{n:03d}", "audio_path": f"audio/c{n:03d}.wav",
                 "station_id": "radio1", "station_name": "Radio 1",
                 "station_language": "english", "status": "ok", "keep": True,
                 "text": f"sentence number {n}", "duration_sec": 5 + n / 10,
                 "asr_lang": "en" if n % 2 else "ms",
                 "recorded_at_utc": f"2026-01-01T{n // 60:02d}:{n % 60:02d}:00"}
                for n in range(250)]
        rows[7].update(text="half a", transcript_issue="cut_off")
        (out / "metadata.jsonl").write_text(
            "".join(r.json.dumps(row) + "\n" for row in rows))
        app.nb.select("transcripts")

        def shown():
            return [app.transcript_rows[i]["id"]
                    for i in app.tr_tree.get_children()]

        self.assertEqual((len(shown()), shown()[0]), (100, "c249"))
        app._turn_page(2)
        self.assertEqual((len(shown()), shown()[-1]), (50, "c000"))
        app._sort_transcripts("dur")
        self.assertEqual(shown()[0], "c249")
        app._sort_transcripts("dur")
        self.assertEqual(shown()[0], "c000")
        app._sort_transcripts("#0")
        self.assertEqual(len(shown()), 100)
        app.tr_language.set(r.pretty_lang("ms"))
        app.tr_filter.set("number 24")
        self.wait(lambda: len(shown()) == 6)             # 24 and 240 to 248
        app._select_page()
        app.root.update()
        self.assertIn("(6)", app.bulk_button.cget("text"))
        app.bulk("approve")
        app.bulk("exclude")
        app.bulk("include")
        changed = [row for row in self.rows() if row.get("reviewed")]
        self.assertEqual(len(changed), 6)
        self.assertTrue(all(row["keep"] for row in changed))
        app._open_check_list()
        self.assertEqual(shown(), ["c007"])
        app.nb.select("home")
        self.assertEqual(app.home_tiles["approved"].get(), "6")
        self.assertEqual(app.todo_tree.get_children(), ("c007",))
        app.todo_tree.selection_set("c007")
        app._open_clip_from(mock.Mock(widget=app.todo_tree))
        self.assertIsNone(app.search_later)       # nothing may undo this
        app.root.update()
        self.assertEqual(app.detail_text.get("1.0", "end").strip(), "half a")
        for name in r.DATASET_GROUPS:
            app.ds_group.set(name)
            app.refresh_dataset()

    def test_record_my_voice(self):
        app = self.app
        app.nb.select("voice")
        self.wait(lambda: app.mics)
        app.voice_lang.set("English")
        app.toggle_mic()
        self.wait(lambda: app.mic and app.mic.seconds > 6.5)
        app.toggle_mic()
        self.wait(lambda: not app.busy and self.rows())
        self.assertEqual(self.rows()[0]["text"], words(0, 12))
        self.assertEqual(len(app.voice_tree.get_children()), 1)

    def test_read_sentences_aloud(self):
        app = self.app
        app.nb.select("voice")
        self.wait(lambda: app.mics)
        app.voice_view.set("read")
        app._show_voice_view()
        first = app.sentence.get()
        self.assertEqual(first, app.sentences[0])
        app.toggle_mic()
        self.wait(lambda: app.mic and app.mic.seconds > 3)
        app.voice_view.set("free")            # not while recording
        app._show_voice_view()
        self.assertEqual(app.voice_view.get(), "read")
        app.toggle_mic()
        self.wait(lambda: not app.busy and self.rows())
        row = self.rows()[0]
        self.assertEqual((row["text"], row["reviewed"], row["asr_lang"]),
                         (first, True, "en"))
        self.assertEqual(app.sentence.get(), app.sentences[1])
        self.assertIn("1 of 40", app.sentence_count.get())
        self.assertEqual(FakeModels.calls, [])
        app._shutdown()                       # writes the waiting tables
        self.assertIn(first, (self.dir / "data" / "metadata.csv").read_text(
            encoding="utf-8-sig"))

    def test_listen_with_the_keyboard(self):
        app, begun = self.app, []
        out = self.dir / "data"
        (out / "audio").mkdir(parents=True)
        rows = []
        for n in (2, 1):                      # the last line is shown first
            r.write_wav(out / f"audio/c{n}.wav", speech(0, 6))
            rows.append({"id": f"c{n}", "audio_path": f"audio/c{n}.wav",
                         "station_id": "radio1", "station_name": "Radio 1",
                         "station_language": "english", "status": "ok",
                         "keep": True, "text": words(0, 6), "duration_sec": 3,
                         "recorded_at_utc": f"2026-01-0{3 - n}T00:00:00",
                         "words_json": r.save_word_timings(out, f"c{n}", [
                             {"word": w, "start": a, "end": b}
                             for w, a, b in listen(speech(0, 6))])})
        (out / "metadata.jsonl").write_text(
            "".join(r.json.dumps(row) + "\n" for row in rows))
        app.player._start = lambda path: begun.append(r._wav_duration(path))
        app.player._stop = lambda: None
        app.nb.select("transcripts")
        app.tr_tree.selection_set(app.tr_tree.get_children()[0])
        app.root.update()
        self.assertEqual(str(app.play_btn.cget("state")), "normal")
        app.tr_tree.focus_force()
        app.root.update()
        app.tr_tree.event_generate("<space>")
        self.wait(lambda: app.player.position > 0.6)
        lit = app.detail_text.tag_ranges("now")
        self.assertEqual(app.detail_text.get(*lit), "word01")
        app._seek(2.5)
        self.assertGreater(app.player.position, 2.4)
        self.wait(lambda: not app.player.playing)
        self.assertEqual(app.play_btn.cget("text"), "Play")
        app.auto_play.set(True)
        app.tr_tree.event_generate("<Return>")
        self.wait(lambda: app.heard["id"] == "c2" and app.player.playing)
        app.tr_tree.event_generate("<Delete>")
        app.root.update()
        state = {row["id"]: (row.get("reviewed"), row["keep"])
                 for row in self.rows()}
        self.assertEqual(state, {"c1": (True, True), "c2": (True, False)})
        self.assertEqual(len(begun), 3)

    def test_get_the_free_model(self):
        app, asked = self.app, []

        def fake(name, progress, stop):
            asked.append(name)
            progress(5, 10)

        app.nb.select("home")
        with mock.patch.object(r, "get_local_model", fake), \
                mock.patch.object(r, "install_local_engine"), \
                mock.patch.object(r, "local_model_problem",
                                  lambda name: "" if asked else "missing"):
            def press(window):
                """Choose the smallest size and press the button."""
                app.root.update()
                frame = window.winfo_children()[0]
                choice = next(w for w in frame.winfo_children()
                              if w.winfo_class() == "TRadiobutton")
                choice.invoke()
                button = frame.winfo_children()[-1].winfo_children()[0]
                self.assertEqual(button.cget("text"), "Download and use")
                button.invoke()

            with mock.patch.object(app.root, "wait_window", press):
                app.get_free_model()
            self.wait(lambda: app._active_profile()["kind"] == "local")
            self.assertEqual(asked, ["base"])
            mine = [p for p in r.load_profiles(self.models)
                    if p["kind"] == "local"]
            self.assertEqual([p["model"] for p in mine], ["base"])
            app.nb.select("models")
            app.root.update()
        self.assertEqual(self.said, [])

    def test_import_compare_and_approve(self):
        app = self.app
        source = self.dir / "talk.wav"
        r.write_wav(source, speech(0, 10))
        app.also_vars["different"].set(True)
        app.also_vars["good-untimed"].set(True)
        with mock.patch.object(filedialog, "askopenfilenames",
                               lambda **_: [str(source)]):
            app.import_audio()
        self.wait(lambda: not app.busy and self.rows())
        row = self.rows()[0]
        self.assertEqual((row["text"], row["n_models"]), (words(0, 10), 3))
        app.nb.select("transcripts")
        app.tr_view.set("Models disagree")
        app.reload_transcripts()
        first = app.tr_tree.get_children()[0]
        app.tr_tree.selection_set(first)
        app.root.update()
        other = next(t for t in row["transcripts"]
                     if t["gateway"] == "different")
        with mock.patch.object(r, "CompareDialog",
                               lambda *_: mock.Mock(result=other)):
            app.compare_models()
        self.assertEqual(self.rows()[0]["text"], other["text"])
        app.detail_text.insert("end", " by me")
        app.root.update()
        app.approve_transcript()
        row = self.rows()[0]
        self.assertTrue(row["reviewed"] and row["edited"])
        self.assertTrue(row["text"].endswith(" by me"))

    def test_record_radio_with_two_models(self):
        app = self.app
        app.nb.select("radio")
        app.start_collection()
        self.assertIn("Tick at least one station", self.said[-1])
        app._pick_set_all(True)
        app.also_vars["good-untimed"].set(True)
        app.clip_mode.set("random")
        app.min_sec.set("5")
        app.max_sec.set("6")
        app.preflight_var.set(False)
        app.unlimited.set(True)
        app.start_collection()
        self.wait(lambda: app.engine)
        self.assertEqual(app.radio_view.get(), "live")
        self.wait(lambda: len(self.rows()) >= 2)
        app.toggle_mic()                       # refused while radio is running
        self.assertIsNone(app.mic)
        app.stop_collection()
        self.wait(lambda: not app.engine and not app.busy)
        done = [row for row in self.rows() if row["status"] == "ok"]
        self.assertGreaterEqual(len(done), 2)
        for row in done:
            self.assertEqual(row["n_models"], 2)
            self.assertIn("word", row["text"])

    def test_more_models_and_repair_from_the_dataset_page(self):
        app = self.app
        source = self.dir / "talk.wav"
        r.write_wav(source, speech(0, 10))
        app.recover_var.set(False)
        app.profile_var.set("stops-early")
        app._add_own([(lambda: r.decode_audio_file(
            source, app.base_args.ffmpeg), "file", "talk.wav")])
        self.wait(lambda: not app.busy and self.rows())
        app.nb.select("dataset")
        good = r.profile_by_ref(app.profiles, "good")
        with mock.patch.object(r, "MoreModelsDialog", lambda *_: mock.Mock(
                result={"models": [good], "sample": 0})):
            app.ask_more_models()
        self.wait(lambda: not app.busy and self.rows()[0].get("n_models") == 2)
        app.run_retry()
        self.wait(lambda: not app.busy)

    def test_training_from_the_window(self):
        app = self.app
        source = self.dir / "talk.wav"
        r.write_wav(source, speech(0, 60))
        app._add_own([(lambda: r.decode_audio_file(
            source, app.base_args.ffmpeg), "file", "talk.wav")])
        self.wait(lambda: not app.busy and len(self.rows()) >= 3)
        app.nb.select("train")
        self.wait(lambda: len(app.train_plan[0]) >= 3)
        ran = []

        def command(folder, script, options):
            ran.append((script, options))
            return [sys.executable, "-c", "import os,sys;"
                    "print('10%', end='\\r'); print('100%');"
                    f"os.makedirs(r'{folder}/my-model', exist_ok=True);"
                    f"open(r'{folder}/my-model/config.json','w').write('1')"]

        with mock.patch.object(r, "training_command", command):
            app.start_training()
            self.wait(lambda: ran and "train" not in app.jobs and not app.busy)
        self.wait(lambda: "ready" in app.train_state.get())
        self.assertEqual(ran[0], ("train.py", ["--base",
                                               "openai/whisper-small"]))
        shown = app.train_log.get("1.0", "end")
        self.assertIn("100%", shown)
        self.assertNotIn("10%\n", shown.replace("100%", ""))
        self.assertEqual(str(app.use_btn.cget("state")), "normal")

        # stopping kills the program and says how to go on
        with mock.patch.object(r, "training_command", lambda *_: [
                sys.executable, "-c", "import time; time.sleep(60)"]):
            app._run_training()
            process = app.jobs["train"]
            app._stop_job("train")
            self.wait(lambda: "Stopped" in app.train_state.get())
        self.assertIsNotNone(process.poll())

        # a voice needs permission first
        app.train_kind.set("tts")
        app.refresh_train()
        self.wait(lambda: app.train_plan[0] and "Counting" not in
                  app.train_summary.get())
        app.prepare_training()
        self.assertIn("Whose voice", self.said[-1])
        self.assertFalse((self.dir / "data" / "training" / "tts").exists())
        app.voice_ok.set(True)
        with mock.patch.object(r, "training_command", lambda *_: [
                sys.executable, "-c", "pass"]):
            app.prepare_training()
            self.wait(lambda: not app.busy)
        self.assertTrue((self.dir / "data/training/tts/train.py").is_file())
        with mock.patch.object(simpledialog, "askstring", lambda *a, **k: ""):
            app.use_my_model()


if __name__ == "__main__":
    unittest.main()
