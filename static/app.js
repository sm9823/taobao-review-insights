// 只负责页面交互；数据清洗、统计、Excel 和 Word 都由 Python 完成。
const reportForm = document.querySelector('#report-form');
const reportStatus = document.querySelector('#report-status');

if (reportForm) {
  reportForm.addEventListener('submit', async (event) => {
    event.preventDefault();
    const mode = event.submitter?.value || 'ai';
    const keyInput = document.querySelector('#api-key');
    const buttons = reportForm.querySelectorAll('button');

    reportStatus.hidden = false;
    if (mode === 'ai' && !keyInput.value.trim()) {
      reportStatus.className = 'report-status error';
      reportStatus.textContent = '请先填写 DeepSeek API Key，或选择下载统计版 Word。';
      keyInput.focus();
      return;
    }

    const formData = new FormData(reportForm);
    formData.set('mode', mode);
    // 统计版不需要密钥；密钥不进入网址、浏览器存储或日志。
    if (mode === 'offline') formData.set('api_key', '');
    keyInput.value = '';
    buttons.forEach((button) => { button.disabled = true; });
    reportStatus.className = 'report-status loading';
    reportStatus.textContent = mode === 'ai'
      ? 'DeepSeek 正在分析汇总数据并生成 Word，通常需要一些时间，请保持页面打开…'
      : '正在整理统计表和词云，生成 Word 文档…';

    try {
      const response = await fetch(reportForm.action, { method: 'POST', body: formData });
      if (!response.ok) {
        const result = await response.json().catch(() => ({}));
        throw new Error(result.error || '报告生成失败，请稍后重试。');
      }
      const blob = await response.blob();
      const disposition = response.headers.get('Content-Disposition') || '';
      const encodedName = disposition.match(/filename\*=UTF-8''([^;]+)/i);
      let filename = '充电宝品牌关注点分析报告.docx';
      if (encodedName) {
        try { filename = decodeURIComponent(encodedName[1]); } catch (_) { /* 使用默认名称 */ }
      }
      const downloadUrl = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = downloadUrl;
      link.download = filename;
      document.body.append(link);
      link.click();
      link.remove();
      // 给浏览器足够时间接收文件后释放内存。
      setTimeout(() => URL.revokeObjectURL(downloadUrl), 30000);
      reportStatus.className = 'report-status';
      reportStatus.textContent = 'Word 报告已生成，已开始下载。可以在浏览器的下载列表中找到它。';
    } catch (error) {
      reportStatus.className = 'report-status error';
      reportStatus.textContent = error instanceof TypeError
        ? '连接中断，请确认本地程序仍在运行；AI 请求若已发出，重新生成前请检查 API 用量。'
        : error.message;
    } finally {
      buttons.forEach((button) => { button.disabled = false; });
    }
  });
}

// 滚动时同步左侧位置提示，不改变页面内容。
const sections = document.querySelectorAll('main section[id]');
if ('IntersectionObserver' in window) {
  const observer = new IntersectionObserver((entries) => {
    for (const entry of entries) {
      if (!entry.isIntersecting) continue;
      document.querySelectorAll('.nav-link').forEach((link) => {
        link.classList.toggle('active', link.getAttribute('href') === '#' + entry.target.id);
      });
    }
  }, { rootMargin: '-10% 0px -65% 0px' });
  sections.forEach((section) => observer.observe(section));
}
