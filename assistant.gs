var AI_V2_CACHE_PREFIX = 'aiansV4:';
var AI_V2_INDEX_KEY = 'aiqidxV4';

var AI_V2_CONTEXT_TTL = 7200;
var AI_V2_HISTORY_LIMIT = 16;
var AI_V2_HISTORY_CHARS = 12000;
var AI_V2_KB_CHAR_BUDGET = 32000;
var AI_V2_MAX_OUTPUT_TOKENS = 4096;
var AI_V2_MAX_CHUNKS = 10;
var AI_V2_MIN_SCORE_THRESHOLD = 1;
var AI_V2_PRIMARY_MAX_MODELS = 2;
var AI_V2_DYNAMIC_MAX_MODELS = 3;
var AI_V2_DYNAMIC_MAX_ATTEMPTS = 1;

var AI_V2_SYNONYMS = {
  'см': 'стиральная машина',
  'пмм': 'посудомоечная машина',
  'взу': 'водонагреватель',
  'свч': 'микроволновка свч печь',
  'зп': 'защита плюс',
  'нрп': 'неремонтопригодность акт',
  'сц': 'сервисный центр',
  'авр': 'акт выполненных работ',
  'то': 'техническое обслуживание',
  'пылесос': 'пылесос пылесосы уборка',
  'пылесосы': 'пылесос пылесосы уборка'
};

var AI_V2_CONTRACT_TO_SECTION = 'Договор «Защита +» от 01.07.2026 — Приложение 2';

var AI_V2_CONTRACT_TO_CATEGORIES = `Телевизоры
Телевизоры плазменные
Мониторы
DVD плееры
Автомагнитолы
Акустические системы
Акустические системы Hi-Fi
Домашние кинотеатры
Звуковые панели
Музыкальные центры
Беспроводные акустические системы Yandex
Стиральные машины
Встраиваемые стиральные машины
Посудомоечные машины
Встраиваемые посудомоечные машины
Плиты с посудомоечной машиной
Сушильные машины
Водонагреватели
Лари
Морозильники
Встраиваемые морозильники
Холодильники
Встраиваемые холодильники
Встраиваемые печи-СВЧ
Духовые шкафы
Микроволновые печи
Электроплиты
Электрические варочные поверхности
Настольные плиты
Эспрессо кофеварки
Кофеварки
Кофемашины
Обогреватели
Вытяжки
Вентиляторы
Увлажнители и очистители воздуха
Пылесосы
Роботы-пылесосы
Вертикальные пылесосы
Стайлеры
Наборы для укладки волос
Фены
Машинки для стрижки волос
Эпиляторы
Наборы для персонального ухода
Электробритвы
Блендеры
Кофемолки
Кухонные комбайны
Ломтерезки
Стеклоочистители
Миксеры
Соковыжималки
Измельчители
Кондиционеры (мобильные и др.)
Кондиционеры (сплит-системы)
Швейные машины и оверлоки
Ирригаторы
Массажеры для тела
Массажные ванночки
Наборы для маникюра и педикюра
Напольные весы
Сауны для лица
Вспениватели
Весы дорожные
Аэрогрили
Йогуртницы
Кухонные весы
Маринаторы
Мороженицы
Вспениватели молока
Пароварки
Попкорницы
Фритюрницы
Электросушки для овощей
Ветчинницы
Стерилизаторы
Отпариватели для одежды
Паровые системы
Пароочистители
Утюги
Термопоты
Электрочайники
Блинницы
Тостеры
Электрошашлычницы
Мультиварки
Бутербродницы
Хлебопечи
Электрогрили
Электропечи
Проводные телефоны
Радиотелефоны DECT
Компьютеры
Ноутбуки
Моноблоки
Консоль стационарная
Смартфоны
GPS-навигаторы
Умные часы
Фитнес трекеры
Видеорегистраторы
Электронные книги
Сотовые телефоны
Планшеты
Планшеты графические
Видеокамеры
Проекторы
Фотоаппараты/Фотокамеры
Экшн камеры
Бороздоделы, штроборезы
Аппараты высокого давления
Дрели
Многофункциональные инструменты
Отбойные молотки
Перфораторы
Плиткорезы
Станки обрабатывающие
Строительные фены
Тали, тельферы
Точильные станки
Фрезеры
Шлифмашины
Шуруповерты, пневмодрели
Электрические ножницы
Электролобзики
Электрорубанки
Аэраторы, вертикуттеры, скарификаторы
Воздуходувки, пылесосы садовые
Газонокосилки
Кусторезы, садовые ножницы
Насосы бытовые
Пилы цепные
Триммеры садовые`.split('\n');

function aiV2IsContractCategoryListQuery_(question) {
  var q = aiV2NormalizeText_(question);
  return /категор|виды техники/.test(q) &&
    /(^|[^а-яa-z0-9])то([^а-яa-z0-9]|$)|техническ|обслужива|работ/.test(q);
}

function aiV2ContractCategoryListAnswer_() {
  return 'В Приложении 2 договора от 01.07.2026 содержится таблица сервисов по ТО. Категории техники в ней:\n— ' +
    AI_V2_CONTRACT_TO_CATEGORIES.join('\n— ');
}

function aiV2ContractToFallback_() {
  return [
    {
      id: 'ai-v2-contract-to-vacuum',
      t: 'Пылесосы — ТО, Приложение 2, стр. 25',
      section: AI_V2_CONTRACT_TO_SECTION,
      tags: 'пылесос пылесосы техническое обслуживание то диагностика визуальный осмотр работы',
      text: 'Пылесосы: Диагностика: визуальный осмотр внешнего состояния на отсутствие дефектов, возникших в процессе эксплуатации.'
    },
    {
      id: 'ai-v2-contract-to-robot',
      t: 'Роботы-пылесосы — ТО, Приложение 2, стр. 25',
      section: AI_V2_CONTRACT_TO_SECTION,
      tags: 'робот пылесосы роботы пылесосы техническое обслуживание то проверка двигателя мотор',
      text: 'Роботы-пылесосы: Проверка двигателя: оценка работы мотора.'
    },
    {
      id: 'ai-v2-contract-to-vertical',
      t: 'Вертикальные пылесосы — ТО, Приложение 2, стр. 25',
      section: AI_V2_CONTRACT_TO_SECTION,
      tags: 'вертикальный пылесос пылесосы техническое обслуживание то чистка фильтров турбощетка электрическая безопасность программное обеспечение',
      text: 'Вертикальные пылесосы: Проверка механизмов: вращения колес, фиксаторов трубы и шланга, оценка работы системы смотки шнура (для проводных моделей). Очистка системы сбора пыли (сухая обработка): очистка контейнера для пыли — удаление мусора из пластикового контейнера или мешка (если предусмотрено конструкцией); очистка многоразовых фильтров, в том числе защищающих двигатель. Очистка системы сбора пыли (влажная обработка): мойка и сушка контейнеров для пыли (если предусмотрено конструкцией). Профессиональное обслуживание щеток и насадок, колес и механизмов вращения мопов: очистка турбощетки и удаление намоток — срезание и удаление волос, ниток и шерсти домашних животных, намотанных на основной валик щетки и его подшипники; очистка боковых щеток (для роботов-пылесосов). Проверка электрической безопасности: визуальный осмотр целостности изоляции кабеля питания. Обновление программного обеспечения: актуализация версии программного обеспечения (при наличии технической возможности и стабильного соединения с сервером изготовителя). Выполняется в рамках ТО только по договорам, заключенным с 15.04.2026.'
    }
  ];
}

function aiV2WithContractTo_(kb) {
  var result = Array.isArray(kb) ? kb.slice() : [];
  aiV2ContractToFallback_().forEach(function (fallback) {
    var exists = result.some(function (item) {
      if (!item) return false;
      if (String(item.id || '') === fallback.id) return true;
      var text = String(item.text || item.content || item.description || item.body || '').toLowerCase().replace(/ё/g, 'е');
      if (fallback.id === 'ai-v2-contract-to-vacuum') {
        return text.indexOf('пылесос') >= 0 && text.indexOf('диагностика') >= 0 && text.indexOf('визуальный осмотр внешнего состояния') >= 0 && text.length < 1000;
      }
      if (fallback.id === 'ai-v2-contract-to-robot') {
        return text.indexOf('роботы-пылесосы') >= 0 && text.indexOf('проверка двигателя') >= 0;
      }
      return text.indexOf('очистка турбощетки') >= 0;
    });
    if (!exists) result.push(fallback);
  });
  return result;
}

function aiV2Hash_(value) {
  var text = String(value || '');
  if (typeof hashToken_ === 'function') return hashToken_(text);
  var hash = 0;
  for (var i = 0; i < text.length; i++) hash = ((hash << 5) - hash + text.charCodeAt(i)) | 0;
  return String(hash);
}

function aiV2NormalizeText_(text) {
  if (typeof normalizeQuestion_ === 'function') return normalizeQuestion_(text);
  return String(text || '').toLowerCase().trim();
}

function aiV2FaqHash_(norm) {
  if (typeof faqHash_ === 'function') return faqHash_(norm);
  return aiV2Hash_(norm);
}

function aiV2ConversationKey_(token, dialogId) {
  return 'ai:ctx:v3:' + aiV2Hash_(String(token || '') + '|' + String(dialogId || ''));
}

function aiV2NormalizeHistory_(history) {
  var input = Array.isArray(history) ? history : [];
  var merged = [];
  input.forEach(function (m) {
    if (!m) return;
    var role = m.role === 'model' ? 'model' : (m.role === 'user' ? 'user' : '');
    var text = String(m.text || '').trim();
    if (!role || !text) return;
    var last = merged[merged.length - 1];
    if (last && last.role === role) last.text += '\n' + text;
    else merged.push({ role: role, text: text });
  });
  while (merged.length && merged[0].role === 'model') merged.shift();
  var result = [];
  var total = 0;
  for (var i = merged.length - 1; i >= 0; i--) {
    var item = merged[i];
    var text = item.text.length > 2000 ? item.text.slice(0, 2000) : item.text;
    total += text.length;
    result.unshift({ role: item.role, text: text });
    if (result.length >= AI_V2_HISTORY_LIMIT || total >= AI_V2_HISTORY_CHARS) break;
  }
  while (result.length && result[0].role === 'model') result.shift();
  return result;
}

function aiV2MergeHistories_(serverHistory, clientHistory) {
  var server = aiV2NormalizeHistory_(serverHistory);
  var client = aiV2NormalizeHistory_(clientHistory);
  if (!server.length) return client;
  if (!client.length) return server;
  return client.length >= server.length ? client : server;
}

function aiV2GetConversation_(token, dialogId) {
  var raw = CacheService.getScriptCache().get(aiV2ConversationKey_(token, dialogId));
  if (!raw) return null;
  try {
    var ctx = JSON.parse(raw);
    if (ctx && ctx.ts && Date.now() - ctx.ts < AI_V2_CONTEXT_TTL * 1000 && Array.isArray(ctx.history)) return ctx;
  } catch (e) {}
  return null;
}

function aiV2SaveConversation_(token, dialogId, history, section) {
  try {
    var clean = aiV2NormalizeHistory_(history);
    CacheService.getScriptCache().put(
      aiV2ConversationKey_(token, dialogId),
      JSON.stringify({ history: clean, section: String(section || ''), ts: Date.now() }),
      AI_V2_CONTEXT_TTL
    );
  } catch (e) {}
}

function aiV2ClearContext_(token, dialogId) {
  try { CacheService.getScriptCache().remove(aiV2ConversationKey_(token, dialogId)); } catch (e) {}
  try { CacheService.getScriptCache().remove('ai:ctx:v2:' + aiV2Hash_(String(token || ''))); } catch (e) {}
}

function aiV2LastUserText_(history) {
  for (var i = history.length - 1; i >= 0; i--) {
    if (!history[i].role || history[i].role !== 'user' || !history[i].text) continue;
    if (typeof isMetaQuestion_ === 'function' && isMetaQuestion_(history[i].text)) continue;
    return history[i].text;
  }
  return '';
}

function aiV2IsFollowup_(question, previousUserText) {
  if (!previousUserText) return false;
  var n = aiV2NormalizeText_(question);
  if (!n) return false;
  var explicit = /^(подробнее|детальнее|расскажи еще|расскажи ещё|а что еще|а что ещё|что еще|что ещё|еще|ещё|уточни|уточни пожалуйста|почему не весь|почему не полный|почему обрезан|продолжить|и что еще|и что ещё|а если|а что если|а в случае|а по поводу|а насчет|а насчёт|а на счет|а что дальше|а что затем|а как быть|а что делать|а почему не|а что с|а что по|а что про|а что насчет|а что насчёт)/;
  if (explicit.test(n)) return true;
  if (n.length > 120) return false;
  if (n.length <= 45 && /^(а|и|то|это|этот|эта|эти|он|она|оно|они|его|её|ее|им|их|в нем|в ней|по нему|по ней|по этому|по этой|по этому вопросу|по этому документу)(?:\s|$)/.test(n)) return true;
  return false;
}

function aiV2Expand_(text) {
  var q = String(text || '');
  Object.keys(AI_V2_SYNONYMS).forEach(function (abbr) {
    var re = new RegExp('(^|[^а-яёa-z0-9])' + abbr + '([^а-яёa-z0-9]|$)', 'i');
    if (re.test(q)) q += ' ' + AI_V2_SYNONYMS[abbr];
  });
  return q;
}

function aiV2RewriteQuery_(question) {
  var q = aiV2Expand_(aiV2NormalizeText_(question));
  if (/как\s+(сделать|оформить|подключить|вернуть|получить)/.test(q)) q += ' инструкция порядок действий правило';
  return q;
}

function aiV2SelectChunks_(question, kb) {
  kb = aiV2WithContractTo_(kb || getAssistantKB_()).filter(function (item) {
    return item && (item.section || item.category) !== 'Код проекта' && String(item.t || item.title || '').indexOf('.gs (код') < 0;
  });
  var normQ = String(aiV2RewriteQuery_(question) || '').toLowerCase().replace(/ё/g, 'е');
  var words = qWords_(normQ).map(function (w) {
    return String(w).toLowerCase().replace(/ё/g, 'е');
  });
  if (!words.length) return [];
  var workListQuery = /(перечень|список|какие\s+работы|что\s+входит|что\s+делают|регламент)/.test(normQ);
  var toQuery = /(^|[^а-яa-z0-9])то([^а-яa-z0-9]|$)|техническ|обслужива|стираль|посудомо|микроволнов|водонагрев/.test(normQ);
  var vacuumCategoryQuery = toQuery && /пылесос|категор/.test(normQ);
  var qStems = {};
  words.forEach(function (w) {
    qStems[w] = String(stemRu_(w) || '').toLowerCase().replace(/ё/g, 'е');
  });
  var scored = kb.map(function (item) {
    var title = String(item.t || item.title || '');
    var tags = String(item.tags || item.keywords || '');
    var text = String(item.text || item.content || item.description || item.body || '');
    var section = String(item.section || item.category || '');
    var hay = (title + ' ' + tags + ' ' + text + ' ' + section).toLowerCase().replace(/ё/g, 'е');
    var titleHay = (title + ' ' + tags + ' ' + section).toLowerCase().replace(/ё/g, 'е');
    var titleStems = {};
    (title + ' ' + tags).toLowerCase().replace(/ё/g, 'е').split(/[^а-яa-z0-9]+/).forEach(function (w) {
      if (w.length >= 3) titleStems[String(stemRu_(w) || '').toLowerCase().replace(/ё/g, 'е')] = true;
    });
    var score = 0;
    words.forEach(function (w) {
      if (w.length < 3) return;
      var weight = (/[0-9]/.test(w) && /[a-z]/.test(w) && w.length > 4) ? 8 : (w.length > 6 ? 2 : 1.5);
      var st = qStems[w];
      var hit = hay.indexOf(w) >= 0 || (st && hay.indexOf(st) >= 0) || (w.length > 6 && hay.indexOf(w.substring(0, w.length - 2)) >= 0);
      var tHit = (st && titleStems[st]) || titleHay.indexOf(w) >= 0;
      if (hit) score += weight;
      if (tHit) score += weight * 1.5;
    });
    for (var i = 0; i < words.length - 1; i++) {
      var phrase = words[i] + ' ' + words[i + 1];
      if (phrase.length > 6 && hay.indexOf(phrase) >= 0) score += 5;
    }
    if (workListQuery && toQuery && /(работ|диагност|осмотр|чистк|проверк|обслужива|техническ)/.test(hay)) score += 4;
    if (vacuumCategoryQuery && String(item.id || '').indexOf('ai-v2-contract-to-') === 0) score += 20;
    return { item: item, score: score };
  }).sort(function (a, b) { return b.score - a.score; });
  if (!scored.length || scored[0].score === 0) return [];
  var topCandidates = scored.slice(0, 30);
  var reranked = topCandidates.map(function (cand) {
    var finalScore = cand.score;
    var text = String(cand.item.text || '').toLowerCase();
    if (finalScore < 5 && !/\d/.test(text) && text.length < 200) finalScore *= 0.5;
    return { item: cand.item, score: finalScore };
  }).sort(function (a, b) { return b.score - a.score; });
  return reranked.filter(function (s) { return s.score >= AI_V2_MIN_SCORE_THRESHOLD; }).slice(0, AI_V2_MAX_CHUNKS).map(function (s) { return s.item; });
}

function aiV2BuildPrompt_(chunks) {
  var budget = AI_V2_KB_CHAR_BUDGET;
  var parts = [];
  var used = 0;
  (chunks || []).forEach(function (c) {
    var title = String(c.t || c.title || '');
    var text = String(c.text || c.content || c.description || c.body || '');
    var section = String(c.section || c.category || '');
    var s = '### ' + title;
    if (section) s += ' [Документ: ' + section + ']';
    s += '\n' + text;
    if (used + s.length > budget) return;
    parts.push(s);
    used += s.length;
  });
  if (!parts.length && chunks && chunks.length) {
    var c = chunks[0];
    var title = String(c.t || c.title || '');
    var text = String(c.text || c.content || c.description || c.body || '');
    parts.push(('### ' + title + '\n' + text).slice(0, budget));
  }
  var kbBlock = parts.length ? 'СПРАВОЧНАЯ БАЗА:\n' + parts.join('\n\n') : 'СПРАВОЧНАЯ БАЗА ПУСТА. Верни ровно строку [NO_ANSWER].';
  var fewShotExamples = '\n\nПРИМЕРЫ ПРАВИЛЬНЫХ ОТВЕТОВ:\n' +
    'Вопрос: "Клиент не принес транспортировочные болты для СМ, что делать?"\n' +
    'Ответ: "Клиент обязан предоставить транспортировочные болты. При их отсутствии сделайте запись в АВР: «Транспортировочные болты отсутствуют. Клиент предупреждён о возможных повреждениях при перевозке».\nОтвет основан на: 911: транспортировочные болты"\n\n' +
    'Вопрос: "А что с транспортировочными болтами?"\n' +
    'Ответ: "Если клиент их не принёс, сделайте запись в АВР: «Транспортировочные болты отсутствуют. Клиент предупреждён о возможных повреждениях при перевозке».\nОтвет основан на: 911: транспортировочные болты"\n\n' +
    'Вопрос: "Какой график работы склада в Дубовлянах?"\n' +
    'Ответ: "[NO_ANSWER]"\n\n';
  return 'Ты — строгий и точный помощник сотрудника портала ПАТИО. ' +
    'Отвечай только на русском, профессионально, точно и лаконично. ' +
    'Отвечай ИСКЛЮЧИТЕЛЬНО на основе СПРАВОЧНОЙ БАЗЫ ниже. Не выдумывай факты, цифры или правила. ' +
    'Используй историю диалога только для понимания вопроса, местоимений и продолжений; не используй её как источник новых фактов. ' +
    'Отвечай полно: включи все существенные пункты из найденных фрагментов, не обрезай списки и не теряй условия. ' +
    'Если в фрагментах есть связанные категории или подкатегории, перечисли все; не оставляй только первые две. ' +
    'Если вопрос неполный или контекст неоднозначен, задай один короткий уточняющий вопрос вместо выдумывания. ' +
    'Если необходимых данных нет в базе — верни ровно одну строку: [NO_ANSWER]. ' +
    'Не используй Markdown или HTML. Списки пиши с новой строки с тире «— ». ' +
    'Структура ответа: 1) суть ответа; 2) при необходимости один короткий уточняющий вопрос в [FOLLOWUP]...[/FOLLOWUP]; 3) последней строкой «Ответ основан на: <название документа из базы>».\n' +
    fewShotExamples + kbBlock;
}

function aiV2IsNoAnswer_(text) {
  if (typeof isNoAnswer_ === 'function') return isNoAnswer_(text);
  return /^\s*\[NO_ANSWER\]\s*$/i.test(String(text || ''));
}

function aiV2CleanAnswer_(text) {
  if (typeof cleanAssistantAnswer_ === 'function') return cleanAssistantAnswer_(text);
  return String(text || '').replace(/\[FOLLOWUP\][\s\S]*?\[\/FOLLOWUP\]/gi, '').replace(/\n?Ответ основан на:\s*[^\n]+/i, '').trim();
}

function aiV2SplitFollowup_(text) {
  if (typeof splitFollowup_ === 'function') return splitFollowup_(text);
  var value = String(text || '');
  var match = value.match(/\[FOLLOWUP\]([\s\S]*?)\[\/FOLLOWUP\]/i);
  var main = value.replace(/\[FOLLOWUP\][\s\S]*?\[\/FOLLOWUP\]/gi, '').trim();
  var follow = match ? match[1].trim() : '';
  if (!follow) {
    var lines = main.split('\n');
    while (lines.length && !lines[lines.length - 1].trim()) lines.pop();
    if (lines.length >= 2) {
      var last = lines[lines.length - 1].trim();
      if (last.length > 5 && last.length < 200 && last.charAt(last.length - 1) === '?') {
        follow = last;
        main = lines.slice(0, -1).join('\n').trim();
      }
    }
  }
  return { main: main, follow: follow };
}

function aiV2FaqGet_(cache, norm) {
  if (norm.length < 8) return null;
  var hit = cache.get(AI_V2_CACHE_PREFIX + aiV2FaqHash_(norm));
  if (!hit) return null;
  try {
    var obj = JSON.parse(hit);
    if (obj && obj.answer && !aiV2IsNoAnswer_(obj.answer)) return obj;
  } catch (e) {}
  return null;
}

function aiV2FaqPut_(cache, norm, answer, section) {
  if (norm.length < 8 || aiV2IsNoAnswer_(answer)) return;
  var h = aiV2FaqHash_(norm);
  var ttl = typeof ASSISTANT_CACHE_TTL === 'number' ? ASSISTANT_CACHE_TTL : 3600;
  cache.put(AI_V2_CACHE_PREFIX + h, JSON.stringify({ answer: String(answer).slice(0, 4000), section: section || '' }), ttl);
  try {
    var idx = JSON.parse(cache.get(AI_V2_INDEX_KEY) || '[]');
    if (!Array.isArray(idx)) idx = [];
    if (!idx.some(function (en) { return en.k === h; })) {
      idx.push({ k: h });
      while (idx.length > 150) idx.shift();
      cache.put(AI_V2_INDEX_KEY, JSON.stringify(idx), ttl);
    }
  } catch (e) {}
}

function aiV2Log_(login, shop, ok, note, question) {
  try {
    var ss = SpreadsheetApp.getActive();
    var log = ss.getSheetByName('ai_log');
    if (!log) {
      log = ss.insertSheet('ai_log');
      log.appendRow(['timestamp', 'login', 'shop', 'ok', 'error', 'question']);
    }
    log.appendRow([new Date(), login || '', shop || '', !!ok, note || '', String(question || '').slice(0, 1000)]);
  } catch (e) {}
}

function aiV2CallOnce_(model, history, sysPrompt) {
  var key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) return { error: 'Ключ API не настроен', retryable: false, kind: 'no_key' };
  var started = Date.now();
  const payload = {
    system_instruction: { parts: [{ text: sysPrompt }] },
    contents: history.map(function (m) {
      return { role: m.role === 'user' ? 'user' : 'model', parts: [{ text: String(m.text || '') }] };
    }),
    generationConfig: { temperature: 0.0, topP: 0.8, maxOutputTokens: AI_V2_MAX_OUTPUT_TOKENS }
  };
  var res;
  try {
    res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
      method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key },
      payload: JSON.stringify(payload), muteHttpExceptions: true
    });
  } catch (err) {
    return { error: 'Сеть недоступна', retryable: true, status: 0, kind: 'network', raw: String(err) };
  }
  var code = res.getResponseCode();
  var body = null;
  try { body = JSON.parse(res.getContentText()); } catch (e) {
    return { error: 'Некорректный ответ API', retryable: code >= 500, status: code, kind: code >= 500 ? 'overload' : 'other' };
  }
  if (code === 200) {
    var cand = body.candidates && body.candidates[0];
    var text = cand && cand.content && cand.content.parts ? cand.content.parts.map(function (p) { return p.text || ''; }).join('') : '';
    var finishReason = cand && cand.finishReason ? String(cand.finishReason) : '';
    if (!text) return { error: 'Модель не вернула ответ', retryable: true, status: code, kind: 'overload' };
    return { text: text, model: model, finishReason: finishReason, durationMs: Date.now() - started };
  }
  var apiErr = (body && body.error && body.error.message) || ('HTTP ' + code);
  var kind = 'other';
  if (code === 429 || code === 503 || code === 500 || code === 502 || code === 504) kind = 'overload';
  else if (code === 404 || /no longer available|not found|not supported/i.test(apiErr)) kind = 'not_found';
  else if (code === 401 || code === 403) kind = 'auth';
  else if (code === 400) kind = 'bad_request';
  return { error: apiErr, raw: apiErr, retryable: (kind === 'overload' || kind === 'network'), status: code, kind: kind };
}

function aiV2Call_(history, sysPrompt) {
  var cache = CacheService.getScriptCache();
  var tried = {};
  var sawOverload = false;
  var sawNotFound = false;
  var sawAuth = false;
  var lastErr = '';
  function tryOne(model, maxAttempts) {
    if (!model || tried[model]) return null;
    tried[model] = true;
    if (cache.get('ai:cd:' + model)) { sawOverload = true; return null; }
    var limit = Math.max(1, maxAttempts || 1);
    for (var attempt = 0; attempt < limit; attempt++) {
      var r = aiV2CallOnce_(model, history, sysPrompt);
      if (r.text) return r;
      lastErr = r.error || lastErr;
      if (r.kind === 'overload') {
        sawOverload = true;
        try { cache.put('ai:cd:' + model, '1', ASSISTANT_MODEL_COOLDOWN_SEC); } catch (e) {}
      }
      if (r.kind === 'not_found') sawNotFound = true;
      if (r.kind === 'auth') sawAuth = true;
      if (!r.retryable) return r;
      if (attempt + 1 < limit) Utilities.sleep(900);
    }
    return null;
  }
  var primary = [ASSISTANT_MODEL].concat((ASSISTANT_MODEL_FALLBACKS || []).slice(0, Math.max(0, AI_V2_PRIMARY_MAX_MODELS - 1)));
  for (var i = 0; i < primary.length; i++) {
    if (!primary[i]) continue;
    var r = tryOne(primary[i], ASSISTANT_MAX_ATTEMPTS_PER_MODEL);
    if (r && r.text) return r;
    if (sawAuth || sawOverload) break;
  }
  if (sawNotFound && !sawOverload && !sawAuth && typeof fetchGeminiModels_ === 'function') {
    var fresh = fetchGeminiModels_(false);
    for (var j = 0; j < Math.min(fresh.length, AI_V2_DYNAMIC_MAX_MODELS); j++) {
      if (!fresh[j]) continue;
      var dynamicResult = tryOne(fresh[j], AI_V2_DYNAMIC_MAX_ATTEMPTS);
      if (dynamicResult && dynamicResult.text) return dynamicResult;
      if (sawAuth || sawOverload) break;
    }
  }
  var friendly;
  if (sawOverload) friendly = 'Помощник временно перегружен, попробуйте через минуту.';
  else if (sawAuth) friendly = 'Ошибка ключа API ИИ. Сообщите администратору.';
  else if (sawNotFound) friendly = 'Модель ИИ недоступна. Сообщите администратору.';
  else friendly = 'Не удалось получить ответ от ИИ. Попробуйте позже.';
  Logger.log('callGeminiV2 final: ' + friendly + ' | lastErr=' + lastErr);
  return { error: friendly };
}

function askAssistantV2(token, question, history, dialogId) {
  var s = validateToken_(token);
  if (!s) return { ok: false, error: 'Сессия истекла, войдите заново' };
  if (!requireAdmin_(token)) return { ok: false, error: 'Раздел временно доступен только администраторам' };
  question = String(question || '').trim().slice(0, 1000);
  if (!question) return { ok: false, error: 'Введите вопрос' };
  var cache = CacheService.getScriptCache();
  var norm = aiV2NormalizeText_(question);
  dialogId = String(dialogId || '').slice(0, 100);

  if (/^(новый диалог|начать заново|очистить диалог|сбросить диалог)(\s|$)/i.test(norm)) {
    aiV2ClearContext_(token, dialogId);
    return { ok: true, reset: true, answer: 'Диалог очищен. Можно задать новый вопрос.', followup: '', section: '', grounded: false, noAnswer: false };
  }

  if (!aiV2IsContractCategoryListQuery_(question) && typeof isMetaQuestion_ === 'function' && isMetaQuestion_(question)) {
    if (/^(привет|здравствуйте|добрый день|добрый вечер)(\s|$)/i.test(norm)) {
      return { ok: true, answer: 'Здравствуйте. Я помощник по документам портала ПАТИО. Напишите вопрос по нужному документу или теме.', followup: 'О каком документе вопрос?', section: '', grounded: false, noAnswer: false, reset: false };
    }
    return { ok: true, answer: typeof metaAnswer_ === 'function' ? metaAnswer_() : 'Я помогаю по документам портала ПАТИО.', followup: 'Что вы ищете?', section: 'Навигация по порталу', grounded: true, noAnswer: false, reset: false };
  }

  var saved = aiV2GetConversation_(token, dialogId);
  var serverHistory = saved && Array.isArray(saved.history) ? saved.history : [];
  var conversation = aiV2MergeHistories_(serverHistory, history);
  var previousUserText = aiV2LastUserText_(conversation);
  var isFollowup = aiV2IsFollowup_(question, previousUserText);

  if (aiV2IsContractCategoryListQuery_(question)) {
    var categoryAnswer = aiV2ContractCategoryListAnswer_();
    var categorySection = AI_V2_CONTRACT_TO_SECTION + ' (стр. 21–31)';
    aiV2Log_(s.login, s.shop || '', true, 'полный индекс категорий', question);
    var categoryHistory = aiV2NormalizeHistory_(conversation.concat([
      { role: 'user', text: question },
      { role: 'model', text: categoryAnswer }
    ]));
    aiV2SaveConversation_(token, dialogId, categoryHistory, categorySection);
    return {
      ok: true,
      answer: categoryAnswer,
      followup: 'Уточните категорию, если нужен перечень работ по ней.',
      section: categorySection,
      grounded: true,
      noAnswer: false,
      reset: false
    };
  }

  if (!isFollowup) {
    var cached = aiV2FaqGet_(cache, norm);
    if (cached) {
      aiV2Log_(s.login, s.shop || '', true, 'кэш V4', question);
      var spC = aiV2SplitFollowup_(cached.answer);
      var cachedHistory = aiV2NormalizeHistory_(conversation.concat([
        { role: 'user', text: question },
        { role: 'model', text: String(cached.answer || '') }
      ]));
      aiV2SaveConversation_(token, dialogId, cachedHistory, cached.section);
      return { ok: true, answer: spC.main, followup: spC.follow, section: cached.section, fromCache: true, grounded: !!cached.section, noAnswer: false, reset: false };
    }
  }

  var globalKey = 'ai:global_rpm';
  if (Number(cache.get(globalKey) || 0) >= ASSISTANT_GLOBAL_RPM_LIMIT) return { ok: false, error: 'Помощник немного занят, попробуйте через минуту' };
  cache.put(globalKey, String(Number(cache.get(globalKey) || 0) + 1), 60);
  var rlKey = 'ailim:' + String(s.login).toLowerCase();
  if (Number(cache.get(rlKey) || 0) >= ASSISTANT_HOURLY_LIMIT) return { ok: false, error: 'Лимит вопросов исчерпан (' + ASSISTANT_HOURLY_LIMIT + ' в час).' };

  var retrievalQuestion = isFollowup && previousUserText ? previousUserText + ' ' + question : question;
  var kb = aiV2WithContractTo_(getAssistantKB_());
  var chunks = aiV2SelectChunks_(retrievalQuestion, kb);
  if (isFollowup && saved && saved.section) {
    var sameDoc = kb.filter(function (item) { return String(item.section || '') === saved.section; });
    if (sameDoc.length) {
      var rest = chunks.filter(function (c) { return String(c.section || '') !== saved.section; });
      chunks = sameDoc.slice(0, 3).concat(rest).slice(0, AI_V2_MAX_CHUNKS);
    }
  }
  var liveQ = aiV2RewriteQuery_(retrievalQuestion);
  chunks = chunks.concat(liveChunksForQuestion_(liveQ)).slice(0, AI_V2_MAX_CHUNKS + 2);

  if (!chunks.length) {
    var emptyAnswer = 'Такой информации у меня пока нет. Уточните, пожалуйста, у руководителя.';
    aiV2Log_(s.login, s.shop || '', true, 'без ответа: нет фрагментов', question);
    var emptyHistory = aiV2NormalizeHistory_(conversation.concat([
      { role: 'user', text: question },
      { role: 'model', text: emptyAnswer }
    ]));
    aiV2SaveConversation_(token, dialogId, emptyHistory, isFollowup && saved && saved.section ? saved.section : '');
    return { ok: true, answer: emptyAnswer, followup: '', section: '', grounded: false, noAnswer: true, reset: false };
  }

  var sys = aiV2BuildPrompt_(chunks);
  var requestHistory = aiV2NormalizeHistory_(conversation.concat([{ role: 'user', text: question }]));
  const r = aiV2Call_(requestHistory, sys);
  const noAnswer = r.text ? aiV2IsNoAnswer_(r.text) : false;
  aiV2Log_(s.login, s.shop || '', !!r.text, r.error || (noAnswer ? 'без ответа' : ''), question);
  if (r.error) return { ok: false, error: r.error };
  cache.put(rlKey, String(Number(cache.get(rlKey) || 0) + 1), 3600);

  var answer = String(r.text || '');
  var sectionMatch = answer.match(/Ответ основан на:\s*([^\n]+)/i) || answer.match(/Источник:\s*([^\n]+)/i);
  var section = sectionMatch ? sectionMatch[1].trim() : '';
  answer = aiV2CleanAnswer_(answer);
  var fr = String(r.finishReason || '').toUpperCase();
  var truncated = !!fr && fr !== 'STOP';
  if (noAnswer) answer = 'Такой информации у меня пока нет. Уточните, пожалуйста, у руководителя.';
  var grounded = !!section;
  if (!noAnswer && !section && answer.length > 120 && /\d/.test(answer)) {
    grounded = false;
    answer += '\n\n⚠️ Ответ не подтверждён ссылкой на базу знаний — сверьтесь с документом или уточните у руководителя.';
  }
  if (truncated && !noAnswer) answer += '\n\n⚠️ Ответ обрезан по лимиту модели или фильтрам безопасности. Сформулируйте вопрос короче или конкретнее.';
  var sp = aiV2SplitFollowup_(answer);
  var historyAnswer = answer + (sp.follow ? '\n' + sp.follow : '');
  var finalHistory = aiV2NormalizeHistory_(requestHistory.concat([{ role: 'model', text: historyAnswer }]));
  aiV2SaveConversation_(token, dialogId, finalHistory, section || (isFollowup && saved && saved.section ? saved.section : ''));
  if (!noAnswer && !truncated && !isFollowup) aiV2FaqPut_(cache, norm, answer, section);
  return {
    ok: true,
    answer: sp.main,
    followup: sp.follow || (noAnswer || truncated ? '' : 'Могу подсказать что ещё?'),
    section: section,
    grounded: grounded,
    noAnswer: noAnswer,
    finishReason: r.finishReason || '',
    reset: false
  };
}

function resetAssistantDialog(token, dialogId) {
  var s = validateToken_(token);
  if (!s) return { ok: false, error: 'Сессия истекла, войдите заново' };
  if (!requireAdmin_(token)) return { ok: false, error: 'Раздел временно доступен только администраторам' };
  aiV2ClearContext_(token, String(dialogId || '').slice(0, 100));
  return { ok: true };
}

function debugAssistantKB_() {
  var kb = aiV2WithContractTo_(getAssistantKB_());
  var query = 'перечень работ по ТО на пылесосы';
  var chunks = aiV2SelectChunks_(query, kb);
  var row = null;
  var rowText = '';
  for (var i = 0; i < kb.length; i++) {
    if (String(kb[i].id || '') === '261') {
      row = kb[i];
      break;
    }
  }
  if (!row) {
    for (var j = 0; j < kb.length; j++) {
      var item = kb[j];
      var text = String(item.text || item.content || item.description || item.body || '');
      if (text.toLowerCase().indexOf('визуальный осмотр внешнего состояния') >= 0) {
        row = item;
        break;
      }
    }
  }
  if (row) rowText = String(row.text || row.content || row.description || row.body || '');
  var contractToCount = kb.filter(function (item) {
    return String(item.section || item.category || '') === AI_V2_CONTRACT_TO_SECTION;
  }).length;
  return {
    total: kb.length,
    contractToCount: contractToCount,
    categoryCount: AI_V2_CONTRACT_TO_CATEGORIES.length,
    rowFound: !!row,
    rowTextLength: rowText.length,
    rowHasVacuum: /пылесос/i.test(rowText),
    rowHasWorkTerms: /(работ|диагност|осмотр|чистк|проверк)/i.test(rowText),
    selectedCount: chunks.length,
    selected: chunks.map(function (item) {
      return {
        title: String(item.t || item.title || ''),
        section: String(item.section || item.category || '')
      };
    })
  };
}

function debugAssistantKB() {
  var result = debugAssistantKB_();
  Logger.log(JSON.stringify(result));
  return {
    total: result.total,
    contractToCount: result.contractToCount,
    categoryCount: result.categoryCount,
    rowFound: result.rowFound,
    rowTextLength: result.rowTextLength,
    rowHasVacuum: result.rowHasVacuum,
    rowHasWorkTerms: result.rowHasWorkTerms,
    selectedCount: result.selectedCount
  };
}

function testAssistantV2() {
  var started = Date.now();
  var r = aiV2Call_(
    [{ role: 'user', text: 'Какой интервал ТО у ноутбука?' }],
    aiV2BuildPrompt_(getStaticKB_())
  );
  Logger.log('V2 RESULT: ' + JSON.stringify(r) + ' | ms=' + (Date.now() - started));
  return JSON.stringify(r);
}

function clearAssistantCacheV2() {
  try {
    var cache = CacheService.getScriptCache();
    var idx = [];
    try {
      idx = JSON.parse(cache.get(AI_V2_INDEX_KEY) || '[]');
      if (!Array.isArray(idx)) idx = [];
    } catch (e) {}
    idx.forEach(function (en) {
      if (en && en.k) { try { cache.remove(AI_V2_CACHE_PREFIX + en.k); } catch (e) {} }
    });
    cache.remove(AI_V2_INDEX_KEY);
    cache.remove('ai:kb:dyn:v2');
    cache.remove('ai:kb:dyn:v3');
    cache.remove('gemini:models:v3');
    return 'Кэш V3 очищен';
  } catch (e) {
    return 'Ошибка: ' + e;
  }
}
