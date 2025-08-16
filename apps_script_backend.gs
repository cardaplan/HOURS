function doGet(e) {
	var params = (e && e.parameter) || {};
	var action = (params.action || 'all').toLowerCase();
	var tz = params.tz || 'America/Sao_Paulo';
	var spreadsheetId = params.spreadsheetId || SPREADSHEET_ID;
	if (!spreadsheetId) {
		return jsonOutput({ error: 'MISSING_SPREADSHEET_ID' });
	}

	try {
		if (action === 'sheet') {
			var name = params.sheet || '';
			var data = getSheetData_(spreadsheetId, name);
			return jsonOutput({ sheet: name, data: data, now: nowISO_(tz), tz: tz });
		}

		if (action === 'status') {
			var status = computeStatus_(spreadsheetId, tz);
			return jsonOutput(status);
		}

		// action === 'all' (default)
		var all = getAllData_(spreadsheetId);
		all.status = computeStatus_(spreadsheetId, tz);
		all.now = nowISO_(tz);
		all.tz = tz;
		return jsonOutput(all);
	} catch (err) {
		return jsonOutput({ error: String(err && err.message || err) });
	}
}

// ===================== CONFIG =====================
// Defina o ID da planilha (ou passe via querystring ?spreadsheetId=...)
// Ex.: https://docs.google.com/spreadsheets/d/SPREADSHEET_ID/edit
var SPREADSHEET_ID = '';

// Nomes das abas (múltiplas opções para tolerar variações)
var SHEET_NAMES = {
	items:      ['Items', 'Itens'],
	categories: ['Categories', 'Categorias'],
	config:     ['Config'],
	hours:      ['Hours', 'Horários', 'Horarios'],
	neighborhoods: ['Bairros', 'Neighborhoods'],
	coupons:    ['Cupons', 'Coupons'],
	closures:   ['Fechamentos', 'Closures'] // opcional
};

// ===================== HELPERS =====================
function jsonOutput(obj) {
	var out = ContentService.createTextOutput(JSON.stringify(obj));
	out.setMimeType(ContentService.MimeType.JSON);
	return out; // Apps Script não permite setar Cache-Control aqui; use cache-busting no cliente
}

function getSheetByPossibleNames_(ss, namesArray) {
	for (var i = 0; i < namesArray.length; i++) {
		var sh = ss.getSheetByName(namesArray[i]);
		if (sh) return sh;
	}
	return null;
}

function getSheetData_(spreadsheetId, sheetNameOrAlias) {
	var ss = SpreadsheetApp.openById(spreadsheetId);
	var sheet = ss.getSheetByName(sheetNameOrAlias);
	if (!sheet) {
		var alias = (sheetNameOrAlias || '').toLowerCase();
		if (alias === 'items' || alias === 'itens') sheet = getSheetByPossibleNames_(ss, SHEET_NAMES.items);
		else if (alias === 'categories' || alias === 'categorias') sheet = getSheetByPossibleNames_(ss, SHEET_NAMES.categories);
		else if (alias === 'config') sheet = getSheetByPossibleNames_(ss, SHEET_NAMES.config);
		else if (alias === 'hours' || alias === 'horarios' || alias === 'horários') sheet = getSheetByPossibleNames_(ss, SHEET_NAMES.hours);
		else if (alias === 'bairros' || alias === 'neighborhoods') sheet = getSheetByPossibleNames_(ss, SHEET_NAMES.neighborhoods);
		else if (alias === 'cupons' || alias === 'coupons') sheet = getSheetByPossibleNames_(ss, SHEET_NAMES.coupons);
		else if (alias === 'fechamentos' || alias === 'closures') sheet = getSheetByPossibleNames_(ss, SHEET_NAMES.closures);
	}
	if (!sheet) return [];

	var values = sheet.getDataRange().getDisplayValues();
	if (!values || values.length < 1) return [];
	var headers = (values[0] || []).map(function(h) { return (h || '').trim(); });
	var out = [];
	for (var r = 1; r < values.length; r++) {
		var row = values[r] || [];
		var obj = {};
		for (var c = 0; c < headers.length; c++) {
			obj[headers[c]] = (row[c] || '').toString().trim();
		}
		// ignorar linhas completamente vazias
		var hasAny = Object.keys(obj).some(function(k) { return obj[k] !== ''; });
		if (hasAny) out.push(obj);
	}
	return out;
}

function getAllData_(spreadsheetId) {
	var ss = SpreadsheetApp.openById(spreadsheetId);
	return {
		items: getNamed_(ss, SHEET_NAMES.items),
		categories: getNamed_(ss, SHEET_NAMES.categories),
		config: getNamed_(ss, SHEET_NAMES.config),
		hours: getNamed_(ss, SHEET_NAMES.hours),
		neighborhoods: getNamed_(ss, SHEET_NAMES.neighborhoods),
		coupons: getNamed_(ss, SHEET_NAMES.coupons),
		closures: getNamed_(ss, SHEET_NAMES.closures) // pode ser []
	};
}

function getNamed_(ss, namesArray) {
	var sh = getSheetByPossibleNames_(ss, namesArray);
	if (!sh) return [];
	var values = sh.getDataRange().getDisplayValues();
	if (!values || values.length < 1) return [];
	var headers = (values[0] || []).map(function(h) { return (h || '').trim(); });
	var out = [];
	for (var r = 1; r < values.length; r++) {
		var row = values[r] || [];
		var obj = {};
		for (var c = 0; c < headers.length; c++) {
			obj[headers[c]] = (row[c] || '').toString().trim();
		}
		var hasAny = Object.keys(obj).some(function(k) { return obj[k] !== ''; });
		if (hasAny) out.push(obj);
	}
	return out;
}

// ===================== STATUS ABERTO/FECHADO =====================
function computeStatus_(spreadsheetId, tz) {
	var ss = SpreadsheetApp.openById(spreadsheetId);
	var hours = getNamed_(ss, SHEET_NAMES.hours) || [];
	var closures = getNamed_(ss, SHEET_NAMES.closures) || [];

	var now = new Date();
	var nowStr = Utilities.formatDate(now, tz, "yyyy-MM-dd'T'HH:mm:ss");
	var todayISO = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
	var dayName = dayOfWeekPtBr_(Utilities.formatDate(now, tz, 'u')); // 1=Mon..7=Sun
	var nowMinutes = parseInt(Utilities.formatDate(now, tz, 'H'), 10) * 60 + parseInt(Utilities.formatDate(now, tz, 'm'), 10);

	var todayPeriods = extractPeriodsForDay_(hours, dayName);
	var closureInfo = getClosureForDate_(closures, todayISO);

	var isClosedSpecial = false;
	var closedReason = '';

	if (closureInfo && closureInfo.closedAllDay) {
		isClosedSpecial = true;
		closedReason = 'closed_all_day';
	} else if (closureInfo && closureInfo.blockedPeriods && closureInfo.blockedPeriods.length) {
		// Remove períodos bloqueados dos períodos normais
		todayPeriods = subtractBlocked_(todayPeriods, closureInfo.blockedPeriods);
		if (!todayPeriods.length) {
			isClosedSpecial = true;
			closedReason = 'blocked_all_periods';
		}
	}

	var isOpen = !isClosedSpecial && isNowInAny_(nowMinutes, todayPeriods);
	var nextClose = isOpen ? nextCloseFrom_(nowMinutes, todayPeriods) : null;
	var nextOpen = isOpen ? null : nextOpenFrom_(nowMinutes, todayPeriods);

	return {
		isOpenNow: isOpen,
		nextClose: nextClose,
		nextOpen: nextOpen,
		day: dayName,
		date: todayISO,
		now: nowStr,
		timezone: tz,
		closedReason: closedReason || null
	};
}

function dayOfWeekPtBr_(uStr) {
	var u = parseInt(uStr, 10); // 1..7
	var map = { 1: 'segunda-feira', 2: 'terça-feira', 3: 'quarta-feira', 4: 'quinta-feira', 5: 'sexta-feira', 6: 'sábado', 7: 'domingo' };
	return map[u] || 'domingo';
}

function nowISO_(tz) {
	return Utilities.formatDate(new Date(), tz, "yyyy-MM-dd'T'HH:mm:ss");
}

function normalizeDay_(s) {
	if (!s) return '';
	s = removeDiacritics_((s + '').toLowerCase().trim());
	s = s.replace(/-feira/g, '');
	s = s.replace(/\s+/g, '');
	return s;
}

function removeDiacritics_(s) {
	return s.normalize('NFD').replace(/[\u0300-\u036f]/g, '');
}

function extractPeriodsForDay_(hours, dayName) {
	var periods = [];
	var target = normalizeDay_(dayName);
	for (var i = 0; i < hours.length; i++) {
		var row = hours[i];
		var rowDay = Object.keys(row).length ? row[Object.keys(row)[0]] : '';
		if (!rowDay) continue;
		if (normalizeDay_(rowDay) !== target) continue;
		var keys = Object.keys(row);
		for (var k = 1; k < keys.length; k++) { // colunas 2..n
			var val = (row[keys[k]] || '').toString().trim();
			var p = normalizePeriod_(val);
			if (p) periods.push(p);
		}
		break; // encontrou o dia
	}
	return periods;
}

function normalizePeriod_(s) {
	if (!s) return '';
	s = (s + '').trim();
	var lower = s.toLowerCase();
	if (!s || lower === '-' || lower.indexOf('fechado') >= 0) return '';
	s = s.replace(/[–—]/g, '-');
	s = s.replace(/\s*\-\s*/g, ' - ');
	return s;
}

function parseTimeToMinutes_(s) {
	if (!s) return null;
	s = (s + '').toLowerCase().trim();
	var m = s.match(/(\d{1,2})(?:[:h](\d{2}))?/);
	if (!m) return null;
	var h = parseInt(m[1], 10);
	var mm = m[2] ? parseInt(m[2], 10) : 0;
	if (h === 24 && mm === 0) return 24 * 60;
	return (h % 24) * 60 + mm;
}

function isNowInAny_(nowMinutes, periods) {
	for (var i = 0; i < periods.length; i++) {
		var p = periods[i];
		if (!p || p.indexOf(' - ') < 0) continue;
		var parts = p.split(' - ');
		var s = parseTimeToMinutes_(parts[0]);
		var e = parseTimeToMinutes_(parts[1]);
		if (s == null || e == null) continue;
		if (e === 0) e = 24 * 60;
		if (nowMinutes >= s && nowMinutes < e) return true;
	}
	return false;
}

function nextCloseFrom_(nowMinutes, periods) {
	for (var i = 0; i < periods.length; i++) {
		var parts = (periods[i] || '').split(' - ');
		if (parts.length !== 2) continue;
		var s = parseTimeToMinutes_(parts[0]);
		var e = parseTimeToMinutes_(parts[1]);
		if (s == null || e == null) continue;
		if (e === 0) return '00h';
		if (nowMinutes >= s && nowMinutes < e) return formatMinutes_(e);
	}
	return null;
}

function nextOpenFrom_(nowMinutes, periods) {
	for (var i = 0; i < periods.length; i++) {
		var parts = (periods[i] || '').split(' - ');
		if (parts.length !== 2) continue;
		var s = parseTimeToMinutes_(parts[0]);
		if (s == null) continue;
		if (nowMinutes < s) return formatMinutes_(s);
	}
	return null;
}

function formatMinutes_(m) {
	var h = Math.floor(m / 60);
	var mm = m % 60;
	return mm === 0 ? (h + 'h') : (h + 'h' + (mm < 10 ? '0' : '') + mm);
}

// ===================== FECHAMENTOS ESPECIAIS (OPCIONAL) =====================
// Esperado: aba "Fechamentos" com colunas: data (yyyy-MM-dd), fechado (Sim/Não), periodos_bloqueados (ex.: "11:00 - 14:00; 18:00 - 21:00")
function getClosureForDate_(closures, isoDate) {
	if (!closures || !closures.length) return null;
	for (var i = 0; i < closures.length; i++) {
		var row = closures[i];
		var d = (row.data || row.date || '').toString().trim();
		if (d !== isoDate) continue;
		var closedRaw = (row.fechado || row.closed || '').toString().trim().toLowerCase();
		var closedAllDay = (closedRaw === 'sim' || closedRaw === 'true' || closedRaw === '1');
		var blockedRaw = (row.periodos_bloqueados || row.blocked || row.intervalos || '').toString().trim();
		var blocked = [];
		if (blockedRaw) {
			var parts = blockedRaw.split(/;|\n/);
			for (var j = 0; j < parts.length; j++) {
				var p = normalizePeriod_(parts[j]);
				if (p) blocked.push(p);
			}
		}
		return { closedAllDay: closedAllDay, blockedPeriods: blocked };
	}
	return null;
}

function subtractBlocked_(periods, blocked) {
	if (!blocked || !blocked.length) return periods.slice();
	var result = [];
	for (var i = 0; i < periods.length; i++) {
		var p = periods[i];
		if (!p || p.indexOf(' - ') < 0) continue;
		var keep = true;
		for (var j = 0; j < blocked.length; j++) {
			if (normalizePeriod_(blocked[j]) === normalizePeriod_(p)) { keep = false; break; }
		}
		if (keep) result.push(p);
	}
	return result;
}