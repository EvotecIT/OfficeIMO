"""Writes the AVIF fixtures with film grain and the hashes of their expected planes.

Needs PyAV (15.1.0 was used), whose wheels carry libaom and dav1d, and NumPy. The pictures are drawn here and encoded with
libaom and one of its grain presets; the expected planes, with the grain added, come from dav1d.
Run: python GenerateGrainFixtures.py
"""
import hashlib, json, pathlib
import av, numpy as np

HERE = pathlib.Path(__file__).resolve().parent
# Restricted range with separate chroma scaling, chroma scaled from luma, and twelve-bit 4:2:2.
CASES = [('grain-restricted', 'yuv420p', 5, 200, 150), ('grain-from-luma', 'yuv420p', 15, 199, 150), ('grain-422-twelve-bit', 'yuv422p12le', 16, 98, 66)]


def write(name, layout, preset, width, height):
    y, x = np.mgrid[0:height, 0:width]
    picture = np.dstack([x * 255 // width, y * 255 // height, (x * 3 + y * 5) % 256]).astype(np.uint8)
    frame = av.VideoFrame.from_ndarray(picture, format='rgb24').reformat(format=layout)
    file = str(HERE / f'{name}.avif')
    with av.open(file, 'w', format='avif') as container:
        stream = container.add_stream('libaom-av1', rate=1)
        stream.width, stream.height, stream.pix_fmt = width, height, layout
        stream.options = {'crf': '25', 'cpu-used': '6', 'still-picture': '1', 'aom-params': f'film-grain-test={preset}'}
        frame.pts = 0
        for packet in stream.encode(frame): container.mux(packet)
        for packet in stream.encode(): container.mux(packet)
    digest = hashlib.sha256()
    with av.open(file) as container:
        assert container.streams.video[0].codec_context.codec.name == 'libdav1d'
        decoded = next(container.decode(video=0))
        for plane in decoded.planes:
            rows = np.frombuffer(plane, np.uint8).reshape(-1, plane.line_size)
            digest.update(rows[:plane.height, :plane.width * (2 if '12' in layout else 1)].tobytes())
    return digest.hexdigest()


if __name__ == '__main__':
    (HERE / 'grain-reference.json').write_text(json.dumps({case[0]: write(*case) for case in CASES}, indent=2) + '\n')
