"""Drawn 3D heads for the video tests. Nobody real: each one comes from a number."""

from __future__ import annotations

from functools import lru_cache

import cv2
import numpy as np

SIZE = 240  # pixels, the head fills about two thirds of this


def _bump(u, v, cu, cv_, su, sv):
    return np.exp(-(((u - cu) / su) ** 2) - ((v - cv_) / sv) ** 2)


@lru_cache(maxsize=64)
def _mesh(seed: int):
    """Points, normals and colours. x is to the viewer's right, y is up, z is towards the viewer."""
    rng = np.random.default_rng(seed)
    n = 140
    lon, lat = np.meshgrid(np.linspace(-np.pi, np.pi, n), np.linspace(-np.pi / 2, np.pi / 2, n))
    # u and v are positions on the front of the face, about -1 to 1.
    x, y, z = np.cos(lat) * np.sin(lon), np.sin(lat), np.cos(lat) * np.cos(lon)
    front = np.clip(z, 0, 1) ** 0.5
    wide, long = rng.uniform(0.70, 0.80), rng.uniform(0.98, 1.08)
    u, v = x, y
    jaw = 1 - 0.30 * np.clip(-v, 0, 1) ** 1.6
    px, py, pz = x * wide * jaw, y * long, z * 0.88
    nose_long = rng.uniform(0.16, 0.24)
    ridge = _bump(u, v, 0, -0.02, 0.11, 0.24) * 0.6 + _bump(u, v, 0, -0.16, 0.14, 0.10)
    eye_y, eye_x = 0.16, rng.uniform(0.33, 0.38)
    sockets = _bump(u, v, -eye_x, eye_y, 0.17, 0.10) + _bump(u, v, eye_x, eye_y, 0.17, 0.10)
    brow = _bump(u, v, -eye_x, eye_y + 0.17, 0.22, 0.07) + _bump(u, v, eye_x, eye_y + 0.17, 0.22, 0.07)
    mouth_y = -0.42
    lips = _bump(u, v, 0, mouth_y + 0.045, 0.22, 0.04) + _bump(u, v, 0, mouth_y - 0.055, 0.19, 0.05)
    chin = _bump(u, v, 0, -0.74, 0.22, 0.12)
    cheeks = _bump(u, v, -0.45, -0.12, 0.2, 0.2) + _bump(u, v, 0.45, -0.12, 0.2, 0.2)
    pz = pz + front * (nose_long * ridge - 0.10 * sockets + 0.05 * brow + 0.055 * lips + 0.07 * chin + 0.03 * cheeks)
    points = np.stack([px, py, pz], -1)
    du, dv = np.gradient(points, axis=1), np.gradient(points, axis=0)
    normals = np.cross(du, dv)
    normals /= np.linalg.norm(normals, axis=-1, keepdims=True) + 1e-9

    skins = np.array([[141, 180, 226], [120, 160, 208], [96, 134, 184], [70, 102, 150], [48, 70, 108], [156, 192, 236]], float)
    hairs = np.array([[30, 34, 42], [24, 48, 84], [70, 110, 160], [90, 90, 96], [18, 18, 20]], float)
    skin, hair = skins[rng.integers(len(skins))], hairs[rng.integers(len(hairs))]
    colour = np.broadcast_to(skin, points.shape).copy()

    def paint(mask, what):
        nonlocal colour
        mask = np.clip(mask, 0, 1)[..., None] * (z > 0.05)[..., None]
        colour = colour * (1 - mask) + np.asarray(what, float) * mask

    soft = lambda d: 1 / (1 + np.exp(d * 60))  # noqa: E731
    paint(cheeks * 0.25, skin * [0.8, 0.8, 1.05])
    paint(sockets * 0.35, skin * 0.62)
    paint((_bump(u, v, -0.07, -0.235, 0.035, 0.025) + _bump(u, v, 0.07, -0.235, 0.035, 0.025)), skin * 0.25)
    for side in (-1, 1):
        ex, ey = (u - side * eye_x) / 0.125, (v - eye_y) / 0.055
        paint(soft((ex**2 + ey**2) ** 0.5 * 0.1 - 0.1), [225, 230, 232])
        paint(soft((((u - side * eye_x) / 0.055) ** 2 + ((v - eye_y) / 0.055) ** 2) ** 0.5 * 0.1 - 0.1), [60, 70, 80] if seed % 2 else [120, 90, 50])
        paint(soft((((u - side * eye_x) / 0.028) ** 2 + ((v - eye_y) / 0.028) ** 2) ** 0.5 * 0.1 - 0.1), [10, 10, 10])
        paint(_bump(u, v, side * eye_x, eye_y + 0.055, 0.14, 0.018), [20, 20, 25])
        paint(_bump(u, v, side * eye_x, eye_y + 0.155, 0.17, 0.035) * 0.95, hair * 0.8)
    paint(np.clip(lips * 1.2, 0, 1) * 0.8, [92, 88, 178])
    paint(_bump(u, v, 0, mouth_y, 0.2, 0.013), [30, 24, 60])
    line = 0.56 + 0.05 * np.cos(u * 5)
    top = 1 / (1 + np.exp((line - v) * 40))
    sides = 1 / (1 + np.exp((z - 0.12) * 30)) * (v > -0.45)
    mask = np.clip(top + sides, 0, 1)[..., None]
    colour = colour * (1 - mask) + hair * mask
    if rng.random() < 0.3:  # a beard
        beard = np.clip(1 / (1 + np.exp((v + 0.30) * 25)) - 1.5 * lips - _bump(u, v, 0, -0.33, 0.1, 0.05), 0, 1) * 0.75
        paint(beard, hair)
    if rng.random() < 0.3:  # glasses
        for side in (-1, 1):
            r = (((u - side * eye_x) / 0.2) ** 2 + ((v - eye_y) / 0.14) ** 2) ** 0.5
            paint(np.exp(-(((r - 1) / 0.09) ** 2)), [25, 25, 25])
    return points, normals, colour


def _turn(yaw, pitch, roll):
    a, b, c = np.radians([yaw, pitch, roll])
    ry = np.array([[np.cos(a), 0, np.sin(a)], [0, 1, 0], [-np.sin(a), 0, np.cos(a)]])
    rx = np.array([[1, 0, 0], [0, np.cos(b), -np.sin(b)], [0, np.sin(b), np.cos(b)]])
    rz = np.array([[np.cos(c), -np.sin(c), 0], [np.sin(c), np.cos(c), 0], [0, 0, 1]])
    return rz @ rx @ ry


@lru_cache(maxsize=4000)
def head(seed: int, yaw: int = 0, pitch: int = 0, roll: int = 0) -> tuple[np.ndarray, np.ndarray, tuple | None]:
    """Picture, mask and the box of the visible face features (None when only hair shows)."""
    points, normals, colour = _mesh(seed)
    turn = _turn(yaw, pitch, roll)
    p, m = points @ turn.T, normals @ turn.T
    flip = np.sign((m * p).sum(-1, keepdims=True))
    m = m * flip
    light = np.array([0.35, 0.45, 0.82])
    shade = 0.42 + 0.66 * np.clip(m @ light, 0, 1)
    half = np.clip(m @ (light + [0, 0, 1]) / np.linalg.norm(light + [0, 0, 1]), 0, 1) ** 24
    lit = np.clip(colour * shade[..., None] + 28 * half[..., None], 0, 255)
    scale = SIZE * 0.36
    big = 2
    sx, sy = (p[..., 0] * scale + SIZE / 2) * big, (-p[..., 1] * scale + SIZE / 2) * big
    image, mask = np.zeros((SIZE * big, SIZE * big, 3), np.uint8), np.zeros((SIZE * big, SIZE * big), np.uint8)
    # neck
    cv2.rectangle(image, (int(SIZE * 0.36 * big), int(SIZE * 0.7 * big)), (int(SIZE * 0.64 * big), SIZE * big), tuple(float(c) for c in colour[70, 70] * 0.6), -1)
    cv2.rectangle(mask, (int(SIZE * 0.36 * big), int(SIZE * 0.7 * big)), (int(SIZE * 0.64 * big), SIZE * big), 255, -1)
    quads = np.stack([np.stack([sx, sy], -1)[:-1, :-1], np.stack([sx, sy], -1)[:-1, 1:], np.stack([sx, sy], -1)[1:, 1:], np.stack([sx, sy], -1)[1:, :-1]], 2)
    depth, facing = p[:-1, :-1, 2], m[:-1, :-1, 2] > -0.05
    ys, xs = np.nonzero(facing)
    order = np.argsort(depth[ys, xs])
    for i in order:
        q = quads[ys[i], xs[i]].astype(np.int32)
        c = lit[ys[i], xs[i]]
        cv2.fillConvexPoly(image, q, (int(c[0]), int(c[1]), int(c[2])))
        cv2.fillConvexPoly(mask, q, 255)
    # Eyes, nose and mouth that can be seen: what a viewer would recognize somebody by.
    n = points.shape[0]
    lon, lat = np.linspace(-np.pi, np.pi, n), np.linspace(-np.pi / 2, np.pi / 2, n)
    u, v = np.cos(lat)[:, None] * np.sin(lon)[None], np.broadcast_to(np.sin(lat)[:, None], (n, n))
    features = (np.abs(u) < 0.5) & (v > -0.55) & (v < 0.38) & (points[..., 2] > 0.2) & (m[..., 2] > 0.15)
    box = None
    if features.sum() > 45:
        box = tuple(float(k) / big for k in (sx[features].min(), sy[features].min(), sx[features].max(), sy[features].max()))
    small = cv2.resize(image, (SIZE, SIZE), interpolation=cv2.INTER_AREA)
    return cv2.GaussianBlur(small, (0, 0), 0.7), cv2.resize(mask, (SIZE, SIZE), interpolation=cv2.INTER_AREA), box


def paste(frame: np.ndarray, seed: int, x: float, y: float, size: float, yaw=0, pitch=0, roll=0) -> tuple | None:
    """Draw a head with its middle at x, y. Gives back the box of the visible features in the frame."""
    image, mask, box = head(seed, int(round(yaw / 4) * 4), int(round(pitch / 5) * 5), int(round(roll / 5) * 5))
    k = size / SIZE
    move = np.array([[k, 0, x - size / 2], [0, k, y - size / 2]])
    h, w = frame.shape[:2]
    how = cv2.INTER_AREA if k < 1 else cv2.INTER_CUBIC
    if k < 0.5:
        s = max(2, int(size))
        image, mask = cv2.resize(image, (s, s), interpolation=how), cv2.resize(mask, (s, s), interpolation=how)
        move[0, 0] = move[1, 1] = size / s
    a = cv2.warpAffine(mask, move, (w, h))[..., None] / 255.0
    drawn = cv2.warpAffine(image, move, (w, h))
    frame[:] = (frame * (1 - a) + drawn * a).astype(np.uint8)
    if box is None:
        return None
    x0, y0, x1, y1 = box[0] * k + x - size / 2, box[1] * k + y - size / 2, box[2] * k + x - size / 2, box[3] * k + y - size / 2
    x0, y0, x1, y1 = max(0, x0), max(0, y0), min(w, x1), min(h, y1)
    return (x0, y0, x1, y1) if x1 - x0 > 2 and y1 - y0 > 2 else None
