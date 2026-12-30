// Gắn vào trang web: <script src="nut-update.js" defer></script>
// Nút Update cần có id="btnUpdate"
document.getElementById('btnUpdate').addEventListener('click', async e => {
  const nut = e.currentTarget;
  nut.disabled = true;
  try {
    const r = await fetch('http://127.0.0.1:8765/capnhat',
      { method: 'POST', headers: { 'X-Capnhat': '1' } });
    alert(await r.text());
  } catch {
    alert('Chưa kết nối được. Hãy chạy capnhat_server.py trên máy này.');
  } finally {
    nut.disabled = false;
  }
});
