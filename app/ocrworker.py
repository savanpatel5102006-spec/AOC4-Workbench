"""OCR runs in a separate helper process. If it runs out of memory or crashes, only the helper dies and the app carries on."""
import multiprocessing as mp, io, time

class OcrFailed(Exception): pass

def _serve(conn, threads):
    import numpy as np
    from PIL import Image
    from rapidocr import RapidOCR
    eng = RapidOCR(params={"Global.log_level": "error", "EngineConfig.onnxruntime.intra_op_num_threads": threads,
                           "EngineConfig.onnxruntime.inter_op_num_threads": 1})
    conn.send("ready")
    while True:
        data = conn.recv()
        if data is None: return
        try:
            img = Image.open(io.BytesIO(data)).convert("RGB")
            r = eng(np.array(img)[:, :, ::-1])
            out = []
            if r.txts is not None:
                for box, t, s in zip(r.boxes, r.txts, r.scores):
                    ys, xs = [p[1] for p in box], [p[0] for p in box]
                    out.append((float(min(xs)), float(sum(ys) / 4), float(max(ys) - min(ys)), t, float(s)))
            conn.send(("ok", out))
        except MemoryError: conn.send(("err", "The computer ran out of memory on this page."))
        except Exception as e: conn.send(("err", str(e)))

class Worker:
    def __init__(self, threads=2, page_timeout=420):
        self.threads, self.timeout, self.p, self.conn = threads, page_timeout, None, None
    def _start(self):
        ctx = mp.get_context("spawn")
        self.conn, child = ctx.Pipe()
        self.p = ctx.Process(target=_serve, args=(child, self.threads), daemon=True); self.p.start()
        if not self.conn.poll(180) or self.conn.recv() != "ready":
            self.stop(); raise OcrFailed("The text-reading helper did not start.")
    def run(self, png_bytes):
        for attempt in (1, 2):
            try:
                if self.p is None or not self.p.is_alive(): self._start()
                self.conn.send(png_bytes)
                if not self.conn.poll(self.timeout):
                    self.stop(); raise OcrFailed(f"One page took longer than {self.timeout // 60} minutes and was stopped.")
                kind, val = self.conn.recv()
                if kind == "ok": return val
                raise OcrFailed(val)
            except (EOFError, BrokenPipeError, ConnectionError):
                self.stop()
                if attempt == 2: raise OcrFailed("The text-reading helper stopped unexpectedly (probably not enough memory). Try fewer or smaller files at a time.")
    def stop(self):
        try:
            if self.p is not None and self.p.is_alive(): self.p.kill()
        except Exception: pass
        self.p = self.conn = None

_worker = None
def get(): 
    global _worker
    if _worker is None: _worker = Worker()
    return _worker
def shutdown():
    global _worker
    if _worker: _worker.stop(); _worker = None
