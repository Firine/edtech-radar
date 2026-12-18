function collectTelegramPosts() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = ss.getSheetByName('Рынок');
  const targetSheetName = 'Лента ТГ';
  let targetSheet = ss.getSheetByName(targetSheetName);

  if (!targetSheet) {
    targetSheet = ss.insertSheet(targetSheetName);
    targetSheet.appendRow(['Дата поста', 'Канал', 'Ссылка на пост', 'Текст поста', 'Собрано']);
  }

  // Читаем существующие ссылки, чтобы не добавлять дубли
  const existingData = targetSheet.getDataRange().getValues();
  const existingUrls = new Set(existingData.slice(1).map(row => String(row[2]).trim()));

  // Забираем каналы с листа «Рынок» (колонка A — название, колонка C — ссылка)
  const sources = sourceSheet.getDataRange().getValues();
  const channels = [];
  for (let i = 1; i < sources.length; i++) {
    const name = String(sources[i][0] || '').trim();
    const url = String(sources[i][2] || '').trim();
    const match = url.match(/t\.me\/([a-zA-Z0-9_]+)/);
    if (match && !match[1].toLowerCase().endsWith('bot')) {
      channels.push({ name: name || match[1], handle: match[1] });
    }
  }

  const now = new Date();
  const weekAgo = new Date(now.getTime() - 7 * 24 * 60 * 60 * 1000);
  const newRows = [];

  for (const ch of channels) {
    try {
      const mirrorUrl = 'https://t.me/s/' + ch.handle;
      const response = UrlFetchApp.fetch(mirrorUrl, {
        muteHttpExceptions: true,
        followRedirects: true
      });
      if (response.getResponseCode() !== 200) continue;

      const html = response.getContentText();
      // Разбиваем HTML на блоки сообщений
      const messageBlocks = html.split('tgme_widget_message_wrap').slice(1);

      for (const block of messageBlocks) {
        const postMatch = block.match(/data-post="([^"]+)"/);
        const timeMatch = block.match(/datetime="([^"]+)"/);
        const textMatch = block.match(/<div class="tgme_widget_message_text[^"]*"[^>]*>([\s\S]*?)<\/div>/);

        if (!postMatch || !timeMatch) continue;

        const postDate = new Date(timeMatch[1]);
        if (postDate < weekAgo) continue;

        const postUrl = 'https://t.me/' + postMatch[1];
        if (existingUrls.has(postUrl)) continue;

        let text = '';
        if (textMatch) {
          text = textMatch[1]
            .replace(/<br\s*\/?>/gi, '\n')
            .replace(/<[^>]+>/g, '')
            .replace(/&nbsp;/g, ' ')
            .replace(/&quot;/g, '"')
            .replace(/&amp;/g, '&')
            .replace(/&lt;/g, '<')
            .replace(/&gt;/g, '>')
            .replace(/\s+/g, ' ')
            .trim();
        }

        if (!text) continue; // пропускаем пустые медиа без текста

        newRows.push([
          Utilities.formatDate(postDate, 'Europe/Moscow', 'yyyy-MM-dd HH:mm'),
          ch.name,
          postUrl,
          text.slice(0, 1500),
          Utilities.formatDate(now, 'Europe/Moscow', 'yyyy-MM-dd')
        ]);
        existingUrls.add(postUrl);
      }

      Utilities.sleep(300); // небольшая пауза между запросами
    } catch (e) {
      Logger.log('Ошибка для канала ' + ch.handle + ': ' + e.message);
    }
  }

  if (newRows.length > 0) {
    targetSheet.getRange(targetSheet.getLastRow() + 1, 1, newRows.length, 5).setValues(newRows);
  }
  Logger.log('Добавлено новых постов: ' + newRows.length);

  // Удаляем посты старше 90 дней (3 месяца)
  const cutoffDate = new Date(now.getTime() - 90 * 24 * 60 * 60 * 1000);
  const allRows = targetSheet.getDataRange().getValues();
  if (allRows.length > 1) {
    const header = allRows[0];
    const keptRows = allRows.slice(1).filter(row => {
      const rowDate = new Date(row[0]);
      return !isNaN(rowDate) && rowDate >= cutoffDate;
    });
    if (keptRows.length < allRows.length - 1) {
      targetSheet.clearContents();
      targetSheet.getRange(1, 1, 1, header.length).setValues([header]);
      if (keptRows.length > 0) {
        targetSheet.getRange(2, 1, keptRows.length, header.length).setValues(keptRows);
      }
      Logger.log('Удалено устаревших постов (>90 дней): ' + (allRows.length - 1 - keptRows.length));
    }
  }
}
