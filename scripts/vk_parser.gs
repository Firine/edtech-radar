function collectVkPosts() {
  const token = PropertiesService.getScriptProperties().getProperty('VK_SERVICE_TOKEN');
  if (!token) {
    throw new Error('Не найден VK_SERVICE_TOKEN в Свойствах скрипта (Настройки проекта).');
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = ss.getSheetByName('VK') || ss.getSheetByName('Рынок');
  if (!sourceSheet) {
    Logger.log('Не найден лист источников: VK');
    return;
  }

  const targetSheetName = 'Лента VK';
  let targetSheet = ss.getSheetByName(targetSheetName);

  if (!targetSheet) {
    targetSheet = ss.insertSheet(targetSheetName);
    targetSheet.appendRow(['Дата поста', 'Группа VK', 'Ссылка на пост', 'Текст поста', 'Собрано']);
  }

  // Читаем существующие ссылки, чтобы не добавлять дубли
  const existingData = targetSheet.getDataRange().getValues();
  const existingUrls = new Set(
    existingData.slice(1).map(row => String(row[2] || '').trim()).filter(Boolean)
  );

  // Определяем индексы колонок по заголовкам (с fallback на A и C)
  const sources = sourceSheet.getDataRange().getValues();
  if (sources.length < 2) {
    Logger.log('На листе VK нет строк с источниками.');
    return;
  }

  const headers = sources[0];
  const nameColIdx = (() => {
    const idx = headers.findIndex(h => {
      const s = String(h).toLowerCase();
      return s.includes('группа') || s.includes('сообщество') || s.includes('название');
    });
    return idx >= 0 ? idx : 0;
  })();

  const urlColIdx = (() => {
    const idx = headers.findIndex(h => String(h).toLowerCase().includes('ссылк'));
    return idx >= 0 ? idx : 2;
  })();

  // Собираем все ссылки vk.ru / vk.com из колонки со ссылкой
  const groups = [];
  const seenDomains = new Set();

  for (let i = 1; i < sources.length; i++) {
    const name = String(sources[i][nameColIdx] || '').trim();
    const url = String(sources[i][urlColIdx] || '').trim();
    const match = url.match(/https?:\/\/(?:vk\.ru|vk\.com)\/([a-zA-Z0-9_.]+)/);
    if (!match) continue;

    const domain = match[1].toLowerCase();
    if (seenDomains.has(domain)) continue;
    seenDomains.add(domain);

    groups.push({ name: name || domain, domain: domain });
  }

  const now = new Date();
  const weekAgoSec = Math.floor((now.getTime() - 7 * 24 * 60 * 60 * 1000) / 1000);
  const newRows = [];

  for (const g of groups) {
    try {
      const apiUrl =
        'https://api.vk.com/method/wall.get' +
        '?domain=' + encodeURIComponent(g.domain) +
        '&count=15' +
        '&filter=owner' +
        '&v=5.199' +
        '&access_token=' + encodeURIComponent(token);

      const response = UrlFetchApp.fetch(apiUrl, { muteHttpExceptions: true });
      const data = JSON.parse(response.getContentText());

      if (data.error) {
        Logger.log('Ошибка VK API для ' + g.domain + ': ' + data.error.error_msg);
        Utilities.sleep(350);
        continue;
      }

      const items = (data.response && data.response.items) ? data.response.items : [];
      for (const post of items) {
        if (!post.date || post.date < weekAgoSec) continue;

        const text = String(post.text || '').replace(/\s+/g, ' ').trim();
        if (!text) continue; // пропускаем пустые репосты/медиа без текста

        const postUrl = 'https://vk.com/wall' + post.owner_id + '_' + post.id;
        if (existingUrls.has(postUrl)) continue;

        const postDate = new Date(post.date * 1000);
        newRows.push([
          Utilities.formatDate(postDate, 'Europe/Moscow', 'yyyy-MM-dd HH:mm'),
          g.name,
          postUrl,
          text.slice(0, 1500),
          Utilities.formatDate(now, 'Europe/Moscow', 'yyyy-MM-dd')
        ]);
        existingUrls.add(postUrl);
      }

      Utilities.sleep(350); // пауза под лимит VK API (3 запроса/сек)
    } catch (e) {
      Logger.log('Ошибка для группы ' + g.domain + ': ' + e.message);
    }
  }

  if (newRows.length > 0) {
    targetSheet.getRange(targetSheet.getLastRow() + 1, 1, newRows.length, 5).setValues(newRows);
  }
  Logger.log('Добавлено новых постов VK: ' + newRows.length);

  // Автоочистка постов старше 90 дней
  const cutoffDate = new Date(now.getTime() - 90 * 24 * 60 * 60 * 1000);
  const allRows = targetSheet.getDataRange().getValues();
  if (allRows.length > 1) {
    const header = allRows[0];
    const keptRows = allRows.slice(1).filter(row => {
      const rowDate = new Date(row[0]);
      return isNaN(rowDate.getTime()) || rowDate >= cutoffDate;
    });
    if (keptRows.length < allRows.length - 1) {
      targetSheet.clearContents();
      targetSheet.getRange(1, 1, 1, header.length).setValues([header]);
      if (keptRows.length > 0) {
        targetSheet.getRange(2, 1, keptRows.length, header.length).setValues(keptRows);
      }
      Logger.log('Удалено устаревших постов VK (>90 дней): ' + (allRows.length - 1 - keptRows.length));
    }
  }
}
