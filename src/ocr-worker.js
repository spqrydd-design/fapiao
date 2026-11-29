// 后台线程：认字和读二维码都放这里，手机界面不卡。
import { recognize, getEngine, isModelCached } from './ocr-engine.js';
import { decodeQr } from './qr.js';

self.onmessage = async (e) => {
  const { id, type } = e.data;
  const reply = (msg, transfer) => self.postMessage({ id, ...msg }, transfer || []);
  try {
    if (type === 'ocr') {
      const lines = await recognize(e.data.image, e.data.model, (got, total) => reply({ progress: { got, total } }));
      reply({ done: true, result: lines });
    } else if (type === 'qr') {
      reply({ done: true, result: await decodeQr(e.data.image) });
    } else if (type === 'warm') {
      await getEngine(e.data.model, (got, total) => reply({ progress: { got, total } }));
      reply({ done: true, result: true });
    } else if (type === 'cached') {
      reply({ done: true, result: await isModelCached(e.data.model) });
    }
  } catch (err) {
    reply({ done: true, error: String(err && err.message || err) });
  }
};
self.postMessage({ ready: true });
