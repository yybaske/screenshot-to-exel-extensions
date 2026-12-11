// 操作ウィンドウが背面・最小化されてもタイマーが間引かれないよう、
// Dedicated Worker で 200ms ごとに tick を送る（メインスレッドのタイマーはバックグラウンドで大きく遅延するため）。
let id = null;
self.onmessage = (e) => {
  if (e.data === 'start' && id === null) id = setInterval(() => self.postMessage(Date.now()), 200);
  if (e.data === 'stop' && id !== null) { clearInterval(id); id = null; }
};
