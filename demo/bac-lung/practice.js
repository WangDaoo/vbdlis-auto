// Trang thử riêng của Bắc Lũng. Dữ liệu chỉ tồn tại trong thẻ đang mở.
(() => {
  const dialog = document.getElementById('practice-box');
  const widget = document.getElementById('manual-widget');
  const picture = () => widget.dataset.picture;
  let puzzle;

  function show() {
    sessionStorage.removeItem('manualDone');
    dialog.showModal();
    if (puzzle) {
      puzzle.reset();
      return;
    }
    puzzle = sliderCaptcha({
      id: widget.id, width: 280, height: 155,
      barText: 'Kéo mảnh ghép vào chỗ trống', loadingText: 'Đang tải ảnh…',
      failedText: 'Chưa khớp, hãy kéo lại', setSrc: picture, localImages: picture,
      onSuccess() {
        sessionStorage.setItem('manualDone', '1');
        dialog.close();
      }
    });
  }

  document.getElementById('blThuXacThuc').addEventListener('click', show);
  document.getElementById('practice-close').addEventListener('click', () => dialog.close());
  document.addEventListener('click', event => {
    if (event.target.closest('#btnLuuHoSo')) {
      sessionStorage.previewSaveClicks = String(Number(sessionStorage.previewSaveClicks || 0) + 1);
    }
  }, true);
  if (new URLSearchParams(location.search).get('captcha') === '1') show();
})();
