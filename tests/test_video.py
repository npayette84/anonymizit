import json
import wave

import numpy as np
import pytest

pytest.importorskip("av")
pytest.importorskip("cv2")
pytest.importorskip("onnxruntime")

import av  # noqa: E402
import films  # noqa: E402
import heads  # noqa: E402
from measure_video import frames, showing  # noqa: E402

from anonymizit import AnonymizitError, NotBuiltYet, Settings, Unsupported, anonymize, faces  # noqa: E402
from anonymizit.engines.video import area, times  # noqa: E402

FAST = {"find_names": False, "ocr": False}


def one_person(tmp_path, seconds=1.2, size=(480, 360), yaw=lambda n: 0, name="in.mp4", **save):
    """A head that moves a little. Gives back the file and the box of the face in each frame."""
    boxes = []

    def pictures():
        for n in range(int(seconds * films.RATE)):
            pixels = np.full((size[1], size[0], 3), (150, 140, 120), np.uint8)
            boxes.append(heads.paste(pixels, 7, 160 + 3 * n, 170, 220, yaw=yaw(n)))
            yield pixels

    path = tmp_path / name
    films.write(path, pictures(), size, seconds, **save)
    return path, boxes


def worst(source, result, boxes):
    return max(showing(a, b, box) for a, b, box in zip(frames(source), frames(result), boxes, strict=True) if box)


def test_a_face_is_covered_in_every_frame_and_the_rest_stays(tmp_path):
    source, boxes = one_person(tmp_path)
    result = anonymize(source, tmp_path / "out.mp4", **FAST)
    assert worst(source, result.output, boxes) < 0.2
    assert result.report.replaced["FACE"] == 1
    for a, b in zip(frames(source), frames(result.output)):
        assert np.abs(a[330:, :80].astype(int) - b[330:, :80]).max() < 12


def test_a_face_that_turns_away_stays_covered(tmp_path):
    source, boxes = one_person(tmp_path, seconds=2, yaw=lambda n: n * 8)
    result = anonymize(source, tmp_path / "out.mp4", **FAST)
    assert worst(source, result.output, boxes) < 0.2


def test_box_instead_of_blur(tmp_path):
    source, boxes = one_person(tmp_path, seconds=0.4)
    result = anonymize(source, tmp_path / "out.mp4", faces="box", **FAST)
    x0, y0, x1, y1 = (int(v) for v in boxes[2])
    assert list(frames(result.output))[2][y0:y1, x0:x1].std() < 4


def test_no_metadata_no_other_track_and_no_sound(tmp_path):
    source, _ = one_person(tmp_path, seconds=0.6)
    with av.open(str(source)) as film:
        assert film.metadata["title"] == "Norvane kickoff" and film.streams.audio
    result = anonymize(source, tmp_path / "out.mp4", **FAST)
    raw = result.output.read_bytes()
    for secret in (b"Norvane", b"Odile", b"secret", b"loci"):
        assert secret in source.read_bytes()
        assert secret not in raw
    with av.open(str(result.output)) as film:
        assert [s.type for s in film.streams] == ["video"]
    assert "Norvane" not in json.dumps(result.report.as_dict())


def test_uneven_frame_times_are_kept(tmp_path):
    stamps = [0, 0.04, 0.2, 0.24, 0.5, 0.54, 0.9, 1.4]
    source, _ = one_person(tmp_path, seconds=8 / films.RATE, stamps=stamps)
    result = anonymize(source, tmp_path / "out.mp4", **FAST)
    with av.open(str(result.output)) as film:
        assert [round(f.time, 2) for f in film.decode(video=0)] == stamps


def test_other_containers_and_odd_sizes(tmp_path):
    source, boxes = one_person(tmp_path, seconds=0.4, name="in.mkv")
    result = anonymize(source, **FAST)
    assert result.output.name == "video-anonymized.mp4"
    assert worst(source, result.output, boxes) < 0.2


def test_known_text_and_logo_are_covered(tmp_path):
    pytest.importorskip("rapidocr")
    film = films.desk(tmp_path, 3, seconds=0.4)
    result = anonymize(film.path, tmp_path / "out.mp4", known_names=film.known, logos=[film.logo], find_names=False)
    seen = 0
    for n, (a, b) in enumerate(zip(frames(film.path), frames(result.output), strict=True)):
        for box, value in film.text[n]:
            if value in film.known or value.startswith("$"):
                seen += 1
                assert showing(a, b, box) < 0.2, (n, value)
        assert showing(a, b, film.logos[n][0]) < 0.2
    assert seen > 50


def test_an_area_can_be_covered_for_a_part_of_the_time(tmp_path):
    source, _ = one_person(tmp_path, seconds=1)
    result = anonymize(source, tmp_path / "out.mp4", cover=["400,300,60,40@0.4-0.6", "0%,90%,10%,10%"], **FAST)
    pictures = list(frames(result.output))
    assert pictures[2][320, 430].min() > 90 and pictures[12][320, 430].max() < 25 and pictures[20][320, 430].min() > 90
    assert all(p[350, 10].max() < 25 for p in pictures)


def test_masked_voice_keeps_the_timing(tmp_path):
    pytest.importorskip("pyworld")
    source, _ = one_person(tmp_path, seconds=2)
    result = anonymize(source, tmp_path / "out.mp4", voice="mask", silence=["0:01-0:01.5"], **FAST)

    def heard(path):
        with av.open(str(path)) as film:
            to = av.AudioResampler(format="flt", layout="mono", rate=24000)
            return np.concatenate([p.to_ndarray()[0] for f in film.decode(audio=0) for p in to.resample(f)])

    before, after = heard(source), heard(result.output)
    assert abs(len(before) - len(after)) < 2500
    assert np.abs(after[int(1.05 * 24000) : int(1.45 * 24000)]).max() < 0.01 < np.abs(after[: 24000 // 2]).max()
    loud = lambda s: np.convolve(np.abs(s[:22000]), np.ones(1200) / 1200, "same")  # noqa: E731
    assert np.corrcoef(loud(before), loud(after))[0, 1] > 0.8

    def pitch(s):
        import pyworld

        f0, _ = pyworld.dio(np.ascontiguousarray(s, dtype=np.float64), 24000)
        return np.median(f0[f0 > 0])

    assert abs(12 * np.log2(pitch(after[:22000]) / pitch(before[:22000]))) > 1.2


def test_what_cannot_be_done_is_refused(tmp_path):
    with pytest.raises(NotBuiltYet):
        Settings(voice="full")
    with pytest.raises(AnonymizitError):
        Settings(voice="loud")
    broken = tmp_path / "broken.mp4"
    broken.write_bytes(b"not a film")
    with pytest.raises(Unsupported):
        anonymize(broken, tmp_path / "out.mp4", **FAST)
    only_sound = tmp_path / "sound.mp4"
    with wave.open(str(tmp_path / "s.wav"), "wb") as w:
        w.setnchannels(1), w.setsampwidth(2), w.setframerate(8000), w.writeframes(bytes(8000))
    (tmp_path / "s.wav").rename(only_sound)
    with pytest.raises(Unsupported):
        anonymize(only_sound, tmp_path / "out.mp4", **FAST)
    assert not (tmp_path / "out.mp4").exists()


def test_times_and_areas():
    assert times("0:12-1:02:03.5") == (12, 3723.5)
    assert area("10%,0,50%,20", 200, 100) == ((20, 0, 120, 20), None)
    for bad in ("12", "5-3", "a-b"):
        with pytest.raises(AnonymizitError):
            times(bad)
    for bad in ("1,2,3", "1,2,0,5", "900,0,5,5"):
        with pytest.raises(AnonymizitError):
            area(bad, 200, 100)


def test_the_model_finds_faces_and_leaves_an_empty_room():
    room = np.full((400, 600, 3), 130, np.uint8)
    assert not faces.find(room)
    box = heads.paste(room, 3, 300, 200, 240)
    found = faces.find(room)[0]
    assert found[0] < box[0] and found[1] < box[1] and found[2] > box[2] and found[3] > box[3] - 5


@pytest.mark.parametrize("turns", [1, 2, 3])
def test_faces_on_their_side_are_found(turns):
    room = np.full((400, 600, 3), 130, np.uint8)
    heads.paste(room, 7, 200, 180, 220)
    middle = faces.find(room)[0]
    turned = faces.find(np.ascontiguousarray(np.rot90(room, turns)), closer=True)[0]
    x, y = (middle[0] + middle[2]) / 2, (middle[1] + middle[3]) / 2
    want = {1: (y, 600 - x), 2: (600 - x, 400 - y), 3: (400 - y, x)}[turns]
    assert abs((turned[0] + turned[2]) / 2 - want[0]) < 12 and abs((turned[1] + turned[3]) / 2 - want[1]) < 12
