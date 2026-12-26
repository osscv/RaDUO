# Train your first model

A guide for people who have never trained a model. You need no graphics card and no programming.

There are two kinds:

| | Speech to text (STT) | Text to speech (TTS) |
| --- | --- | --- |
| What it does | Listens and writes down the words | Reads text aloud in your voice |
| Good for | Accents, names and words that other models get wrong | Your own voice for videos, games or a reading aid |
| What it learns from | Clips with the right text next to them | Clips of **one** speaker with the right text |

You will almost always **fine-tune**: take a model that already understands speech, and teach it your clips. Building one from zero needs hundreds of hours of audio.

## Step 1: Collect clips

The model learns exactly what you give it. Clean audio and correct text matter more than a large amount.

| Goal | Aim for |
| --- | --- |
| A first try, to see how it works | 10 to 20 minutes |
| An STT model that is better at your topic or accent | 1 to 5 hours |
| A voice | 30 minutes or more, one speaker, quiet room |

The easiest good clips: open **My voice**, choose **Read sentences aloud**, and read one sentence after the other. The text is already correct, so there is nothing to check. You can read the sentences that come with RaDUO, or a text file of your own with one sentence per line. Use words and names your model should know.

![Reading sentences aloud](images/voice.png)

For STT you can also use radio and imported files. A voice is only ever built from your own recordings.

## Step 2: Check the text

Open **Transcripts**. Press <kbd>Space</kbd> to listen, correct the text, and press <kbd>Enter</kbd> to approve and go on. Tick **Play a clip when I select it** to go even faster.

Sentences you read aloud are approved already.

## Step 3: Train

Open **Train a model** and choose what to build. It says how many clips are ready and why others are left out.

### Without a strong graphics card: Google Colab, free

Google lends you a computer with a graphics card for a few hours. You need a Google account, and your clips are uploaded to Google.

1. Press **More ways to train**, then **Train for free on Google Colab**. RaDUO makes one `.zip` file and opens the notebook in your browser.
2. In the notebook, choose *Runtime*, *Change runtime type*, **T4 GPU**, *Save*.
3. Press the round play button of each step, from top to bottom. Step 1 asks for the `.zip` file.
4. The last step downloads `my-model.zip`.
5. In RaDUO, press **More ways to train**, then **Bring in a finished model**, and choose that file.

Colab ends a session when it is idle for long or the free time is used up, so download the model as soon as it is finished.

[Open the notebook](https://colab.research.google.com/github/osscv/RaDUO/blob/main/training/RaDUO_training.ipynb)

### With an NVIDIA graphics card

Press **Start training**. The first time, 2 to 6 GB are downloaded. If you stop, or the computer restarts, press it again and choose to continue.

## Step 4: Look at the result

For STT, RaDUO keeps some clips aside that the model never sees. At the end it compares. This example comes from a small test with computer-made speech; real recordings improve less:

```text
error rate on 40 clips it never saw: 15.3% -> 3.5% (lower is better)
```

The error rate is the share of words that are wrong. If the second number is not lower, the model did not learn anything useful from these clips; see below.

For TTS, listen to `sample1-before.wav` and `sample1-after.wav` in the folder `my-model`.

## Step 5: Use it

Press **Use my model**.

- **STT:** *My trained model* now appears next to the other models. Choose it on *Radio*, or let it check the others under **Ask more models**.
- **TTS:** type a sentence and save it as a sound file.

The first use installs the same 2 to 6 GB as training, unless you trained on this computer.

## If it does not go well

Rounds and clips at once are settings in step 3 of the notebook. On your own computer, use the [command line](../README.md#command-line), for example `train stt --batch 4 --epochs 3`.

| What you see | Try this |
| --- | --- |
| "Out of memory" | Fewer clips at once: 4 or 2 instead of 8. Or a smaller model |
| The error rate does not go down | More clips, and check that their text is really right |
| The error rate goes up | Fewer rounds, for example 3 instead of 5 |
| Good on your clips, bad elsewhere | More speakers, places and topics in the clips |
| The voice mumbles or skips words | More clips, shorter sentences, a quieter room |
| The voice speaks another language badly | SpeechT5 learned English. Use the same folder with [Piper](https://github.com/OHF-Voice/piper1-gpl) instead |

## Words you will meet

| Word | Meaning |
| --- | --- |
| **Fine-tune** | Teach a finished model something new, instead of starting from zero |
| **Epoch, round** | The model has seen every clip once |
| **Batch** | How many clips it looks at together. Smaller needs less memory |
| **Word error rate** | Wrong, missing and extra words, compared with the right text |
| **Validation, test** | Clips kept aside to measure honestly |
| **GPU** | A graphics card. It trains many times faster than the processor |

## Before you share a model

A model can repeat what it learned. Check that you may use the recordings, and that every person whose voice is in them agrees. See the [Terms of Use](../TERMS.md).
