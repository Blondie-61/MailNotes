/** A local, monochrome puff; the caller retains rollback until deletion succeeds. */
export async function playStickyDeleteEffect(): Promise<() => void> {
  if (window.matchMedia("(prefers-reduced-motion: reduce)").matches) return () => {};
  const paper = document.getElementById("app") || document.body;
  const canvas = document.createElement("canvas");canvas.className = "sticky-delete-smoke";
  canvas.setAttribute("aria-hidden", "true");document.body.append(canvas);
  const ctx = canvas.getContext("2d");if (!ctx) { canvas.remove();return () => {}; }
  const w = innerWidth, h = innerHeight, ratio = Math.min(devicePixelRatio || 1, 2);
  canvas.width = w * ratio;canvas.height = h * ratio;ctx.scale(ratio, ratio);
  const radius = Math.max(26, Math.min(w, h) * .17);
  const particles = Array.from({ length: 28 }, (_, i) => {
    const angle = i * 2.399963, distance = radius * (.6 + (i % 7) / 5);
    return { x: Math.cos(angle) * distance, y: Math.sin(angle) * distance,
      size: radius * (.24 + (i % 5) * .07), shade: 170 + (i % 6) * 13, delay: (i % 4) * .018 };
  });
  document.documentElement.classList.add("sticky-delete-effect");
  const animation = paper.animate([
    { transform: "scale(1)", opacity: 1, offset: 0 },
    { transform: "scale(.94)", opacity: .9, offset: .12 },
    { transform: "scale(.12)", opacity: 0, offset: .36 },
    { transform: "scale(.08)", opacity: 0, offset: 1 }
  ], { duration: 720, fill: "forwards", easing: "cubic-bezier(.3,0,.2,1)" });
  let frame = 0, disposed = false;
  const cleanup = () => { disposed = true;cancelAnimationFrame(frame);animation.cancel();canvas.remove();document.documentElement.classList.remove("sticky-delete-effect"); };
  const start = performance.now();
  await new Promise<void>(resolve => {
    const draw = (now: number) => {
      if (disposed) { resolve();return; }
      const t = Math.min(1, (now - start) / 720);ctx.clearRect(0, 0, w, h);
      for (const p of particles) {
        const age = Math.max(0, Math.min(1, (t - .13 - p.delay) / .77));
        if (age <= 0) continue;
        const spread = 1 - Math.pow(1 - age, 2), size = p.size * (.45 + spread * 1.7);
        const x = w / 2 + p.x * spread, y = h / 2 + p.y * spread - radius * age * .28;
        const alpha = Math.min(1, age * 10) * Math.pow(1 - age, 1.25) * .8;
        const gradient = ctx.createRadialGradient(x, y, size * .08, x, y, size);
        gradient.addColorStop(0, `rgba(${p.shade},${p.shade},${p.shade},${alpha})`);
        gradient.addColorStop(.55, `rgba(${p.shade},${p.shade},${p.shade},${alpha * .75})`);
        gradient.addColorStop(1, `rgba(${p.shade},${p.shade},${p.shade},0)`);
        ctx.fillStyle = gradient;ctx.beginPath();ctx.arc(x, y, size, 0, Math.PI * 2);ctx.fill();
      }
      if (t < 1) frame = requestAnimationFrame(draw);else resolve();
    };
    frame = requestAnimationFrame(draw);
  });
  return cleanup;
}
