# Videos

```bash
anonymizit meeting.mov -o out/meeting.mp4 --name "Boreal Freight Inc." --logo logo.png --review private/
```

You can use MP4, MOV, M4V, MKV, WebM and AVI files. The result is always an MP4.

- **Faces** are blurred, or covered with a solid box if you use `--faces box`.
- **Names, amounts and other details on screen** are covered with the same labels as in documents.
- **Logos** are covered if you provide a picture of them with `--logo`. You can repeat the option.
- **QR codes and barcodes** are covered.
- **Sound** is removed by default.

## Fixing what was missed

Watch the result from start to finish. If something needs fixing, run the command again with one of these options:

| Problem | Fix |
|---|---|
| A face, logo or sign is still visible | `--cover 900,40,200,120@0:05-0:12` covers that area (x, y, width, height) for that time. Percentages work too |
| Someone says a name | `--silence 0:12-0:15` removes the sound for that time. You only need this with `--voice mask` |
| You're not sure about a spot | `possible-faces.html` in the review folder shows the doubtful ones, each with the text to paste after `--cover` |

## Voices

| `--voice` | What you hear | Protection |
|---|---|---|
| `mute` (default) | Nothing | Full |
| `mask` | The same words, names included, in a changed voice | Weak. People who know the voice may recognize it, and the change can be partly undone |
| `full` | A new voice | Not available yet |

`mask` needs the `voice` extra. The install script adds it when there is a C++ compiler, or can get one. By hand, it's `pip install -e ".[voice]"`.

## Limitations

- **Spoken names aren't detected.** With `--voice mask`, you can still hear them. Listen to the result and use `--silence`.
- **Faces** that are very small, dark or half hidden can be missed. The back of a head isn't detected, but a face that turns away stays covered for another second and a half.
- **Logos** are only found if you provide a picture of them, or if they contain a name that can be read.
- **Everything else stays visible:** clothes, tattoos, license plates, the room and the street. Body language stays too.
- **Text that flashes by** can be missed if it's on screen for less than about a third of a second while the rest of the picture moves, or for a single frame of a fast scroll.
- **Speed:** expect about eight times the length of the video on a four-core computer, and more if a lot of text moves. The graphics card isn't used.
- **HDR and 10-bit videos** are converted to standard colors.
- **Several sound tracks:** only the first one is kept.
