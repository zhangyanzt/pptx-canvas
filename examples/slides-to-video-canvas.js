/**
 * Example: Converting pptx-canvas rendered slides into a 1080p browser video
 * using HTML5 Canvas + MediaRecorder (the core pipeline behind https://slidesvideo.com).
 */
export async function slidesToVideoBlob(pptxFile, { PptxCanvas, JSZip, presetShapes, secondsPerSlide = 4 }) {
  const { slides } = await PptxCanvas.parseAndRender(pptxFile, {
    maxWidth: 1920,
    jszip: JSZip,
    presetShapes,
  });

  const stage = document.createElement('canvas');
  stage.width = 1920;
  stage.height = 1080;
  const ctx = stage.getContext('2d');

  const stream = stage.captureStream(30);
  const mimeType = MediaRecorder.isTypeSupported('video/mp4')
    ? 'video/mp4'
    : 'video/webm;codecs=vp9';

  const recorder = new MediaRecorder(stream, { mimeType, videoBitsPerSecond: 5_000_000 });
  const chunks = [];
  recorder.ondataavailable = (e) => e.data.size && chunks.push(e.data);

  const stopped = new Promise((resolve) => {
    recorder.onstop = () => resolve(new Blob(chunks, { type: mimeType }));
  });

  recorder.start(250);
  for (const slide of slides) {
    ctx.fillStyle = '#0f172a';
    ctx.fillRect(0, 0, stage.width, stage.height);
    const scale = Math.min(stage.width / slide.canvas.width, stage.height / slide.canvas.height);
    const dw = slide.canvas.width * scale;
    const dh = slide.canvas.height * scale;
    ctx.drawImage(slide.canvas, (stage.width - dw) / 2, (stage.height - dh) / 2, dw, dh);
    await new Promise((r) => setTimeout(r, secondsPerSlide * 1000));
  }

  recorder.stop();
  return stopped;
}
