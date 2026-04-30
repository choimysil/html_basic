document.getElementById('openBtn').addEventListener('click', async () => {
    const result = await window.electronAPI.openWord();
  
    if (!result.ok) {
      alert('파일을 열지 못했습니다\n' + result.message);
    }
  });

document.getElementById('reportBtn').addEventListener('click', async () => {
    const result = await window.electronAPI.openReport();

    if (!result.ok) {
      alert('파일을 열지 못했습니다\n' + result.message);
    }
  });

document.getElementById('applyBlueThemeBtn').addEventListener('click', async () => {
    const result = await window.electronAPI.applyBlueTheme();

    if (!result.ok) {
      if (result.cancelled) return;
      alert('테마 적용 실패\n' + result.message);
    } else {
      alert('파란 테마가 적용되었습니다.');
    }
  });

document.getElementById('newBlueBtn').addEventListener('click', async () => {
    const result = await window.electronAPI.newBluePresentation();

    if (!result.ok) {
      alert('새 발표자료 생성 실패\n' + result.message);
    }
  });

document.getElementById('youtubeBtn').addEventListener('click', async () => {
    await window.electronAPI.openYoutube();
  });