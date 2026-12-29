var PORTAL_SEARCH_MAX_RESULTS = 5;
var PORTAL_SEARCH_TOP_CHARS = 12000;
var PORTAL_SEARCH_OTHER_CHARS = 3000;

function portalSearchNormalize_(value) {
  return String(value || '').toLowerCase().replace(/ё/g, 'е')
    .replace(/[^а-яa-z0-9\s+]/g, ' ').replace(/\s+/g, ' ').trim();
}

function portalSearchStem_(word) {
  if (typeof stemRu_ === 'function') {
    return String(stemRu_(word) || '').toLowerCase().replace(/ё/g, 'е');
  }
  var w = String(word || '').toLowerCase().replace(/ё/g, 'е');
  var endings = ['иями', 'ями', 'ами', 'ией', 'иям', 'ием', 'иях', 'ию', 'ия', 'ии', 'ие', 'ий', 'ыми', 'ими', 'ого', 'его', 'ому', 'ему', 'ых', 'их', 'ая', 'яя', 'ое', 'ее', 'ую', 'юю', 'ой', 'ей', 'ом', 'ем', 'ам', 'ям', 'ах', 'ях', 'ов', 'ев', 'ы', 'и', 'а', 'я', 'о', 'е', 'у', 'ю', 'й', 'ь'];
  for (var i = 0; i < endings.length; i++) {
    var ending = endings[i];
    if (w.length - ending.length >= 3 && w.lastIndexOf(ending) === w.length - ending.length) {
      return w.slice(0, w.length - ending.length);
    }
  }
  return w;
}

function portalSearchTokens_(question) {
  var norm = portalSearchNormalize_(question);
  var raw = norm ? norm.split(' ') : [];
  var stop = {
    'что': true, 'какой': true, 'какая': true, 'какие': true, 'где': true,
    'когда': true, 'почему': true, 'зачем': true, 'нужно': true, 'нужна': true,
    'пожалуйста': true, 'помоги': true, 'помогите': true, 'покажи': true,
    'найди': true, 'найти': true, 'расскажи': true, 'скажи': true, 'ответь': true,
    'на': true, 'по': true, 'для': true, 'с': true, 'из': true, 'у': true,
    'в': true, 'во': true, 'и': true, 'а': true, 'но': true, 'или': true,
    'то': true, 'техническое': true, 'обслуживание': true, 'работа': true,
    'работы': true, 'работ': true, 'перечень': true, 'список': true
  };
  var seen = {};
  var words = [];
  raw.forEach(function (word) {
    if (word.length < 2 || stop[word] || seen[word]) return;
    seen[word] = true;
    words.push(word);
  });
  return { norm: norm, words: words.length ? words : raw };
}

function portalSearchText_(item) {
  return String(item.text || item.content || item.description || item.body || '');
}

function portalSearchScore_(item, tokens, norm) {
  var title = String(item.t || item.title || '');
  var tags = String(item.tags || item.keywords || '');
  var section = String(item.section || item.category || '');
  var text = portalSearchText_(item);
  var hay = portalSearchNormalize_(title + ' ' + tags + ' ' + section + ' ' + text);
  var titleHay = portalSearchNormalize_(title + ' ' + tags + ' ' + section);
  var score = 0;
  tokens.forEach(function (word) {
    var stem = portalSearchStem_(word);
    var hit = hay.indexOf(word) >= 0 || (stem.length >= 3 && hay.indexOf(stem) >= 0);
    var titleHit = titleHay.indexOf(word) >= 0 || (stem.length >= 3 && titleHay.indexOf(stem) >= 0);
    if (hit) score += 2;
    if (titleHit) score += 5;
  });
  if (norm && hay.indexOf(norm) >= 0) score += 10;
  if (/(^|\s)то(\s|$)|техническ|обслужива|работ|перечень|список/.test(norm) &&
      /диагност|осмотр|проверк|чистк|обслужива|работ/.test(hay)) score += 10;
  return score;
}

function portalSearchIsWorkListQuery_(norm) {
  return /(перечень|список|какие\s+работы|что\s+входит|что\s+делают|регламент|(^|\s)то(\s|$)|техническ|обслужива)/.test(norm);
}

function portalSearchIsContractWorkItem_(item) {
  var title = String(item.t || item.title || '');
  var section = String(item.section || item.category || '');
  var source = String(item.source || '');
  var meta = portalSearchNormalize_(title + ' ' + section + ' ' + source);
  var text = portalSearchNormalize_(portalSearchText_(item));
  return /договор|защита|dogovor|zashhita|contract/.test(meta) &&
    /диагност|осмотр|проверк|чистк|обслужива|работ/.test(text);
}

function portalSearchUniqueKb_(kb) {
  var seen = {};
  return (Array.isArray(kb) ? kb : []).filter(function (item) {
    if (!item) return false;
    var title = String(item.t || item.title || '');
    var section = String(item.section || item.category || '');
    var text = portalSearchText_(item);
    var key = title + '|' + section + '|' + text.length + '|' + text.slice(0, 80) + '|' + text.slice(-80);
    if (seen[key]) return false;
    seen[key] = true;
    return true;
  });
}

function portalSearchInstrDocuments_() {
  var cacheKey = 'portal:instr:docs:v1';
  var cache = typeof CacheService !== 'undefined' ? CacheService.getScriptCache() : null;
  if (cache) {
    var cached = cache.get(cacheKey);
    if (cached) {
      try { return JSON.parse(cached); } catch (e) {}
    }
  }
  if (typeof HtmlService === 'undefined') return [];
  try {
    var raw = HtmlService.createTemplateFromFile('Instr').getRawContent();
    var match = String(raw || '').match(/const docs=\[([\s\S]*?)\];/);
    if (!match) return [];
    var docs = [];
    match[1].split('\n').forEach(function (line) {
      var text = line.trim().replace(/,$/, '');
      if (text.charAt(0) !== '{' || text.charAt(text.length - 1) !== '}') return;
      var json = text.replace(/([\{,]\s*)([A-Za-z]+):/g, '$1"$2":');
      try {
        var doc = JSON.parse(json);
        if (!doc.t || !doc.l || !/^https?:\/\//i.test(doc.l)) return;
        docs.push({
          title: String(doc.t || ''),
          description: String(doc.d || ''),
          category: String(doc.c || ''),
          keywords: String(doc.k || ''),
          url: String(doc.l || '')
        });
      } catch (e) {}
    });
    if (cache) {
      try { cache.put(cacheKey, JSON.stringify(docs), 300); } catch (e) {}
    }
    return docs;
  } catch (e) {
    return [];
  }
}

function portalSearchInstrKb_() {
  return portalSearchInstrDocuments_().map(function (doc) {
    return {
      t: doc.title,
      title: doc.title,
      tags: [doc.category, doc.keywords, doc.description].join(' '),
      text: doc.title + '\n' + doc.description + '\nКатегория: ' + doc.category + '\nКлючевые слова: ' + doc.keywords,
      section: 'Instr — ' + doc.category,
      source: 'Instr — ' + doc.category,
      url: doc.url,
      instr: true
    };
  });
}

function portalSearchKb_() {
  var kb = typeof getAssistantKB_ === 'function' ? getAssistantKB_() : [];
  if (typeof aiV2WithContract_ === 'function') {
    kb = aiV2WithContract_(kb);
  } else if (typeof aiV2ContractPdfChunks_ === 'function') {
    kb = kb.concat(aiV2ContractPdfChunks_());
  }
  kb = kb.concat(portalSearchInstrKb_());
  return portalSearchUniqueKb_(kb);
}

function portalSearchIsCategoryList_(question) {
  var q = portalSearchNormalize_(question);
  return /категор|виды техники/.test(q) &&
    (/(^|\s)то(\s|$)|техническ|обслужива|работ/.test(q));
}

function portalSearchCategoryList_() {
  if (typeof AI_V2_CONTRACT_TO_CATEGORIES !== 'undefined' && Array.isArray(AI_V2_CONTRACT_TO_CATEGORIES)) {
    return {
      categories: AI_V2_CONTRACT_TO_CATEGORIES.slice(),
      source: typeof AI_V2_CONTRACT_TO_SECTION !== 'undefined' ? AI_V2_CONTRACT_TO_SECTION : ''
    };
  }
  return { categories: [], source: '' };
}

function portalSearch(token, question) {
  var s = validateToken_(token);
  if (!s) return { ok: false, error: 'Сессия истекла, войдите заново' };
  if (!requireAdmin_(token)) return { ok: false, error: 'Раздел доступен только администраторам' };
  question = String(question || '').trim().slice(0, 1000);
  if (!question) return { ok: false, error: 'Введите запрос' };

  var started = Date.now();
  if (portalSearchIsCategoryList_(question)) {
    var categoryData = portalSearchCategoryList_();
    if (categoryData.categories.length) {
      return {
        ok: true,
        query: question,
        categories: categoryData.categories,
        source: categoryData.source,
        results: [],
        durationMs: Date.now() - started
      };
    }
  }

  var kb = portalSearchKb_();
  var parsed = portalSearchTokens_(question);
  var scored = kb.map(function (item) {
    return { item: item, score: portalSearchScore_(item, parsed.words, parsed.norm) };
  }).filter(function (entry) {
    return entry.score > 0;
  }).sort(function (a, b) {
    return b.score - a.score;
  });
  if (portalSearchIsWorkListQuery_(parsed.norm)) {
    scored.sort(function (a, b) {
      var aContract = portalSearchIsContractWorkItem_(a.item) ? 1 : 0;
      var bContract = portalSearchIsContractWorkItem_(b.item) ? 1 : 0;
      if (aContract !== bContract) return bContract - aContract;
      return b.score - a.score;
    });
  }

  var results = [];
  var seen = {};
  for (var i = 0; i < scored.length && results.length < PORTAL_SEARCH_MAX_RESULTS; i++) {
    var item = scored[i].item;
    var title = String(item.t || item.title || '');
    var section = String(item.section || item.category || '');
    var text = portalSearchText_(item);
    var key = item.instr ? ('instr|' + title + '|' + section) : (section || title || (text.length + '|' + text.slice(0, 80) + '|' + text.slice(-80)));
    if (seen[key]) continue;
    seen[key] = true;
    var limit = results.length === 0 ? PORTAL_SEARCH_TOP_CHARS : PORTAL_SEARCH_OTHER_CHARS;
    results.push({
      title: title,
      section: section,
      source: String(item.source || ''),
      url: String(item.url || ''),
      text: text.slice(0, limit),
      truncated: text.length > limit,
      score: Math.round(scored[i].score * 10) / 10
    });
  }

  return {
    ok: true,
    query: question,
    results: results,
    total: kb.length,
    durationMs: Date.now() - started,
    message: results.length ? '' : 'По вашему запросу ничего не найдено. Попробуйте название категории или документа.'
  };
}
