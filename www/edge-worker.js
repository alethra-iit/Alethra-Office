/* Deteksi tepi di utas terpisah agar pratinjau kamera tidak tersendat. */
importScripts('edge.js');
let cv;
onmessage = e => {
  const b = e.data;
  let q = null;
  try {
    cv = cv || new OffscreenCanvas(1, 1);
    cv.width = b.width; cv.height = b.height;
    const x = cv.getContext('2d', { willReadFrequently:true });
    x.drawImage(b, 0, 0);
    q = self.EdgeDetect.find(x.getImageData(0, 0, b.width, b.height).data, b.width, b.height);
  } catch(err){ console.warn(err); }
  b.close();
  postMessage(q);
};
