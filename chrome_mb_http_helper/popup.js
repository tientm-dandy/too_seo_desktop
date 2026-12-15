// Keep exactly one HTTP Helper dashboard tab per Chrome profile.
const button = document.getElementById('go');
button.addEventListener('click', async () => {
  const token = document.getElementById('token').value.trim();
  const error = document.getElementById('error');
  if (!token || token.length < 16) {
    error.textContent = 'Hãy dán mã kết nối trong Nhật ký Tool SEO.';
    return;
  }
  try {
    await chrome.storage.session.set({toolSeoToken: token});
    const url = chrome.runtime.getURL('dashboard.html');
    const existing = await chrome.tabs.query({url});
    if (existing.length > 0) {
      // Completed dashboards are safe to replace for the NEXT batch. Never
      // create another dashboard when a batch is still processing.
      const tab = existing[0];
      if ((tab.title || '').includes('Tool SEO HTTP - Đã kết thúc')) {
        await chrome.tabs.remove(tab.id);
        await chrome.tabs.create({url});
      } else {
        await chrome.tabs.update(tab.id, {active:true});
        await chrome.windows.update(tab.windowId, {focused:true});
      }
    } else {
      await chrome.tabs.create({url});
    }
    window.close();
  } catch (err) {
    error.textContent = 'Không mở được bảng điều khiển: ' + String(err.message || err);
  }
});
