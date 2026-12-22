"""The sound of a video: silent parts and the voice mask.

The mask moves the pitch, flattens the melody and changes the size of the voice, by amounts that
are drawn at random for each file and drift while somebody speaks. It keeps every word and its
timing. It is not a strong protection: a determined person can partly undo it.
"""

from __future__ import annotations

import secrets

import numpy as np

RATE = 24000
PIECE, SHARED = 20.0, 0.5  # seconds worked on at once, and the part two pieces share


def available() -> bool:
    try:
        import pyworld  # noqa: F401
    except ImportError:
        return False
    return True


def silence(sound: np.ndarray, rate: int, times) -> None:
    """Zero the sound between each start and end, in seconds."""
    for start, end in times:
        sound[max(0, int(start * rate)) : max(0, int(np.ceil(end * rate)))] = 0


class Mask:
    def __init__(self) -> None:
        self.random = np.random.default_rng(secrets.randbits(64))
        way = 1 if self.random.random() < 0.5 else -1
        # Semitones, and how much longer or shorter the throat seems.
        self.pitch = way * self.random.uniform(3.0, 5.5)
        self.throat = 1 + way * self.random.uniform(0.10, 0.17)
        self.keep = self.random.uniform(0.45, 0.65)  # part of the melody that stays
        self._phase = self.random.uniform(0, 2 * np.pi, 6)
        self._speed = self.random.uniform(0.02, 0.15, 6)

    def _drift(self, times: np.ndarray, which: int) -> np.ndarray:
        waves = [np.sin(2 * np.pi * self._speed[i] * times + self._phase[i]) for i in range(which, which + 3)]
        return np.sum(waves, axis=0) / 3

    def _piece(self, sound: np.ndarray, start: float) -> np.ndarray:
        import pyworld

        if np.abs(sound).max(initial=0) < 1e-4:
            return np.zeros_like(sound)
        f0, times = pyworld.dio(sound, RATE, f0_floor=60, f0_ceil=500)
        f0 = pyworld.stonemask(sound, f0, times, RATE)
        shape = pyworld.cheaptrick(sound, f0, times, RATE)
        breath = pyworld.d4c(sound, f0, times, RATE)
        clock = times + start
        voiced = f0 > 0
        if voiced.any():
            middle = np.median(np.log(f0[voiced]))
            step = (self.pitch + 1.2 * self._drift(clock, 0)) * np.log(2) / 12
            f0 = np.where(voiced, np.exp(middle + (np.log(np.maximum(f0, 1)) - middle) * self.keep + step), 0)
        bins = np.arange(shape.shape[1], dtype=float)
        throat = self.throat + 0.03 * self._drift(clock, 3)
        for i in range(len(shape)):
            shape[i] = np.exp(np.interp(bins / throat[i], bins, np.log(shape[i] + 1e-16)))
            breath[i] = np.interp(bins / throat[i], bins, breath[i])
        made = pyworld.synthesize(f0, np.ascontiguousarray(shape), np.ascontiguousarray(breath), RATE)
        made = made[: len(sound)]
        return np.pad(made, (0, len(sound) - len(made)))

    def __call__(self, sound: np.ndarray) -> np.ndarray:
        """One channel at RATE. The result is exactly as long."""
        sound = np.ascontiguousarray(sound, dtype=np.float64)
        out = np.zeros_like(sound)
        step, shared = int((PIECE - SHARED) * RATE), int(SHARED * RATE)
        at = 0
        while at < len(sound):
            part = sound[at : at + step + shared]
            made = self._piece(part, at / RATE)
            ramp = np.ones(len(part))
            if at:
                n = min(shared, len(part))
                ramp[:n] = np.linspace(0, 1, n)
            if at + step + shared < len(sound):
                ramp[-shared:] = np.linspace(1, 0, shared)
            out[at : at + len(part)] += made * ramp
            if at + step + shared >= len(sound):
                break
            at += step
        top = np.abs(out).max(initial=0)
        return out if top <= 0.98 else out * (0.98 / top)
