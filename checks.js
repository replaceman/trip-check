// 출석(도착) 체크 저장 큐 — 빠르게 여러 번 눌러도 마지막 상태만, 순서대로, 한 번에 모아서 저장
// 사용: CheckQ.init({ api, getData, onChange, onError }); CheckQ.toggle(sched, sid, on); CheckQ.state(sched, sid)
const CheckQ = (() => {
  const want = {};       // 아직 서버에 확정 안 된 상태: key -> { sched, sid, on, sent }
  const confirmed = {};  // 서버가 저장한 상태(불러오기 응답보다 최신일 수 있음): key -> { on, time, at }
  let inflight = false, timer = null, opt = {};
  const key = (sched, sid) => sched + '|' + sid;

  function init(o) { opt = o; }
  function toggle(sched, sid, on) {
    want[key(sched, sid)] = { sched, sid, on, sent: false };
    opt.onChange && opt.onChange();
    clearTimeout(timer); timer = setTimeout(flush, 450);
  }
  // 화면에 보여줄 체크 상태: 보내는 중 > 방금 저장됨(불러온 자료보다 최신) > 불러온 자료
  function state(sched, sid, loadedAt) {
    const k = key(sched, sid);
    if (want[k]) return { on: want[k].on, time: '', saving: true };
    const c = confirmed[k];
    const d = opt.getData && opt.getData();
    const fromData = d && (d.checks || []).find(x => x.scheduleId === sched && x.sid === sid);
    if (c && (!loadedAt || c.at > loadedAt)) return { on: c.on, time: c.time };
    return fromData || null;
  }
  function pending() { return Object.keys(want).length; }

  async function flush() {
    if (inflight) { clearTimeout(timer); timer = setTimeout(flush, 300); return; }
    const batch = Object.entries(want).filter(([, v]) => !v.sent);
    if (!batch.length) return;
    inflight = true;
    batch.forEach(([, v]) => v.sent = true);
    try {
      const r = await opt.api('setChecks', { items: batch.map(([, v]) => ({ scheduleId: v.sched, sid: v.sid, on: v.on })) });
      const at = Date.now();
      batch.forEach(([k, v]) => {
        confirmed[k] = { on: v.on, time: r.time || '', at };
        if (want[k] === v) delete want[k];   // 그 사이 또 눌렀으면 새 상태는 남겨 둠
      });
    } catch (e) {
      batch.forEach(([k, v]) => { if (want[k] === v) v.sent = false; });
      opt.onError && opt.onError(e);
      clearTimeout(timer); timer = setTimeout(flush, 2500);   // 잠시 뒤 다시 시도
    } finally {
      inflight = false;
      opt.onChange && opt.onChange();
      if (Object.values(want).some(v => !v.sent)) { clearTimeout(timer); timer = setTimeout(flush, 300); }
    }
  }
  window.addEventListener('beforeunload', e => { if (pending()) { e.preventDefault(); e.returnValue = ''; } });
  return { init, toggle, state, pending };
})();
