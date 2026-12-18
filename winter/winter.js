/* 겨울특강 공용: 신청 마감까지 남은 날, 내리는 눈 */
(() => {
  const DEADLINE = "2026-12-31"; // 여기만 고치면 마감 날짜가 바뀌어요
  const el = document.getElementById("dday");
  if (el) {
    const [y, m, d] = DEADLINE.split("-").map(Number);
    const n = new Date(), today = new Date(n.getFullYear(), n.getMonth(), n.getDate());
    const left = Math.round((new Date(y, m - 1, d) - today) / 864e5);
    el.innerHTML = left > 0 ? `신청 마감까지 <b>D-${left}</b>`
      : left === 0 ? `<b>오늘 신청 마감</b>`
      : `신청 기간이 끝났어요 · 자리는 전화로 문의해 주세요`;
  }
  const c = document.getElementById("snow");
  if (!c) return;
  const x = c.getContext("2d"); let W, H, F = [];
  const size = () => { W = c.width = c.offsetWidth; H = c.height = c.offsetHeight;
    F = Array.from({ length: Math.round(W / 16) }, () => ({ x: Math.random() * W, y: Math.random() * H, r: 1 + Math.random() * 2.6, s: .3 + Math.random() * .7, d: Math.random() * 6 })); };
  const draw = () => { x.clearRect(0, 0, W, H); x.fillStyle = getComputedStyle(document.body).getPropertyValue("--snow").trim() || "rgba(150,195,235,.75)";
    F.forEach(f => { x.beginPath(); x.arc(f.x, f.y, f.r, 0, 7); x.fill(); }); };
  size(); addEventListener("resize", size);
  if (matchMedia("(prefers-reduced-motion:reduce)").matches) { draw(); return; }
  (function step(t) { F.forEach(f => { f.y += f.s; f.x += Math.sin(t / 1500 + f.d) * .3; if (f.y > H) { f.y = -5; f.x = Math.random() * W; } }); draw(); requestAnimationFrame(step); })(0);
})();
