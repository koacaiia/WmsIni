import { initializeApp } from "https://www.gstatic.com/firebasejs/10.12.5/firebase-app.js";
import { get, getDatabase, push, ref, remove, set, update } from "https://www.gstatic.com/firebasejs/10.12.5/firebase-database.js";
import { getAuth, signInAnonymously } from "https://www.gstatic.com/firebasejs/10.12.5/firebase-auth.js";
import { getToken, initializeAppCheck, ReCaptchaEnterpriseProvider } from "https://www.gstatic.com/firebasejs/10.12.5/firebase-app-check.js";

const FIREBASE_DB_ROOT_PATH = "wms/consignee";
const CONSIGNEE_ROW_NODE_KEYS = ["재고목록", "반입일_BL_품목"];

const firebaseConfig = {
	apiKey: "AIzaSyDLzmZyt5nZwCk98iZ6wi01y7Jxio1ppZQ",
	authDomain: "fine-bondedwarehouse.firebaseapp.com",
	databaseURL: "https://fine-bondedwarehouse-default-rtdb.asia-southeast1.firebasedatabase.app",
	projectId: "fine-bondedwarehouse",
	storageBucket: "fine-bondedwarehouse.appspot.com",
	messagingSenderId: "415417723331",
	appId: "1:415417723331:web:15212f190062886281b576",
	measurementId: "G-SWBR4359JQ"
};

const headers = [
	"재고이관일",
	"반입일",
	"BL",
	"내국관리번호",
	"팔렛트 유형",
	"품목",
	"유통기한",
	"팔렛트 보관료",
	"사용 팔렛트 입고수량",
	"반입수량(EA)",
	"반입수량(PLT)",
	"부족수량(SHORTAGE)/EA",
	"파손수량(EA)",
	"파손수량(PLT)",
	"파손출고수량(EA)",
	"출고가능수량(EA)",
	"출고가능수량(PLT)",
	"총재고수량(EA)",
	"총재고수량(PLT)",
	"비고",
	"적재수량(PLT당)",
	"보관료발생일",
	"프리타임",
	"보관요율(팔렛트당)"
];

const defaultVisibleHeaders = new Set([
	"반입일",
	"BL",
	"품목",
	"출고가능수량(EA)",
	"출고가능수량(PLT)",
	"총재고수량(EA)",
	"총재고수량(PLT)",
	"비고",
	"적재수량(PLT당)"
]);

const app = document.getElementById("app");
const STOCK_DETAIL_KEYS = [
	"BL", "내국관리번호", "반입수량(EA)", "반입수량(PLT)", "반입일", "보관료발생일", "보관요율(팔렛트당)",
	"부족수량(SHORTAGE)_EA", "비고", "사용 팔렛트 입고수량", "유통기한", "재고이관일", "적재수량(PLT당)",
	"총재고수량(EA)", "총재고수량(PLT)", "출고가능수량(EA)", "출고가능수량(PLT)", "파손수량(EA)", "파손수량(PLT)",
	"파손출고수량(EA)", "팔렛트 보관료", "팔렛트 유형", "품목", "프리타임"
];
const state = {
	database: null,
	sheetNames: [],
	sheetRowsByName: {},
	activeSheetName: "",
	showAllColumns: false,
	selectedRowIndices: new Set(),
	orderRequests: {},
	selectedCell: null,
	sheetLoadError: "",
	activeView: "schedule",
	scheduleYear: "",
	scheduleYears: [],
	scheduleTemplateHtml: "",
	expandedScheduleGroups: new Set(),
	scheduleMonths: [],
	scheduleRecordsByMonth: {},
	scheduleCacheYear: "",
	scheduleLoadedStart: -1,
	scheduleLoadedEnd: -1,
	scheduleBusy: false,
	scheduleRequestId: 0,
	scheduleListMode: null,
	scheduleSelection: new Map(),
	scheduleRowRecords: new Map(),
	scheduleLoadedRecords: [],
	undecidedRecords: [],
	scheduleColumnFilters: new Map(),
	summary: { mode: "week", date: "", startDate: "", endDate: "", requestId: 0 },
	excelUpload: null
};

const INCARGO_ROOT_PATH = "DeptName/WareHouseDept2/InCargo";
const UNDECIDED_DATE = "미정";
const RECYCLEBIN_PATH = "DeptName/WareHouseDept2/recyclebin";
const LIST_MODE_LABELS = { report: "report(재고등록)", edit: "목록수정", delete: "목록삭제" };
const SUMMARY_TAB_LABEL = "입고목록 요약";
const SUMMARY_MODE_LABELS = { week: "주간", month: "월간", year: "연간", range: "기간검색" };
const SUMMARY_WEEKDAY_LABELS = ["일", "월", "화", "수", "목", "금", "토"];

const VIEW_TABS = [
	{ id: "schedule", label: "스케줄" },
	{ id: "stock", label: "재고" },
	{ id: "purchase-order", label: "구매 발주서" }
];

const REPORT_TABS_STORAGE_KEY = "wms.reportTabs";

function loadReportTabs() {
	try {
		const tabs = JSON.parse(localStorage.getItem(REPORT_TABS_STORAGE_KEY) || "[]");
		return Array.isArray(tabs) ? tabs.filter((tab) => tab && typeof tab.id === "string" && typeof tab.label === "string") : [];
	} catch {
		return [];
	}
}

function saveReportTabs() {
	localStorage.setItem(REPORT_TABS_STORAGE_KEY, JSON.stringify(state.reportTabs));
}

state.reportTabs = loadReportTabs();

function sanitizeFirebaseFieldKey(fieldName) {
	const normalized = String(fieldName ?? "").trim().replace(/[.$#[\]/]/g, "_");
	return normalized || "field";
}

function escapeHtml(value) {
	return String(value ?? "")
		.replace(/&/g, "&amp;")
		.replace(/</g, "&lt;")
		.replace(/>/g, "&gt;")
		.replace(/"/g, "&quot;")
		.replace(/'/g, "&#39;");
}

const APP_CHECK_SITE_KEY = "6LeewTIuAAAAAJ5mLaHGzGicmQ1hJSYppoKbjsyL";
const APP_CHECK_LOCAL_DEBUG_TOKEN = "F3641E63-63CB-4C2D-8DEB-49C10EA4B540";

let firebaseAuth = null;
let firebaseAppCheck = null;

async function initFirebaseDatabase() {
	const firebaseApp = initializeApp(firebaseConfig);
	if (["localhost", "127.0.0.1"].includes(location.hostname)) {
		self.FIREBASE_APPCHECK_DEBUG_TOKEN = APP_CHECK_LOCAL_DEBUG_TOKEN;
	}
	firebaseAppCheck = initializeAppCheck(firebaseApp, {
		provider: new ReCaptchaEnterpriseProvider(APP_CHECK_SITE_KEY),
		isTokenAutoRefreshEnabled: true
	});
	firebaseAuth = getAuth(firebaseApp);
	await signInAnonymously(firebaseAuth);
	state.database = getDatabase(firebaseApp);
}

async function getAppCheckTokenWithRetry(attempts = 3) {
	let lastError = null;
	for (let i = 0; i < attempts; i++) {
		try {
			return (await getToken(firebaseAppCheck, i > 0)).token;
		} catch (error) {
			lastError = error;
			await new Promise(resolve => setTimeout(resolve, 1000 * (i + 1)));
		}
	}
	throw lastError;
}

async function fetchDatabaseRest(path) {
	const idToken = await firebaseAuth.currentUser.getIdToken();
	const appCheckToken = await getAppCheckTokenWithRetry();
	const url = `${firebaseConfig.databaseURL}/${path}.json?shallow=true&auth=${encodeURIComponent(idToken)}`;
	return fetch(url, { cache: "no-store", headers: { "X-Firebase-AppCheck": appCheckToken } });
}

function getVisibleColumnIndexes() {
	return headers.reduce((indexes, headerLabel, index) => {
		if (state.showAllColumns || defaultVisibleHeaders.has(headerLabel)) {
			indexes.push(index);
		}
		return indexes;
	}, []);
}

function parseRowsFromSheetNode(sheetNode) {
	if (!sheetNode || typeof sheetNode !== "object") {
		return [];
	}

	if (Array.isArray(sheetNode)) {
		return sheetNode
			.map((row) => (Array.isArray(row) ? row.map((cell) => String(cell ?? "").trim()) : []))
			.filter((row) => row.some((cell) => cell !== ""));
	}

	const keyedContainer = CONSIGNEE_ROW_NODE_KEYS.find(
		(nodeKey) => sheetNode[nodeKey] && typeof sheetNode[nodeKey] === "object"
	);
	const rowContainer = keyedContainer ? sheetNode[keyedContainer] : sheetNode;

	const rowEntries = Object.entries(rowContainer).filter(([key, value]) => {
		if (key === "_meta") {
			return false;
		}
		return value && typeof value === "object" && !Array.isArray(value);
	});

	return rowEntries.map(([, rowObject]) => {
		const fieldLookup = rowObject;
		return headers.map((headerLabel) => {
			if (headerLabel in fieldLookup) {
				return String(fieldLookup[headerLabel] ?? "").trim();
			}

			const safeKey = sanitizeFirebaseFieldKey(headerLabel);
			return String(fieldLookup[safeKey] ?? "").trim();
		});
	});
}

function extractSheetRows(sheetName) {
	const rows = state.sheetRowsByName[sheetName];
	if (!Array.isArray(rows)) {
		return [];
	}
	return rows;
}

function openRowEditPopup(rowIndex, focusColIndex) {
	closeRowEditPopup();

	const row = state.sheetRowsByName[state.activeSheetName]?.[rowIndex];
	if (!row) {
		return;
	}

	const fieldsHtml = getVisibleColumnIndexes()
		.map(
			(index) => `
				<label class="row-edit-field">
					<span class="row-edit-label">${escapeHtml(headers[index])}</span>
					<input type="text" class="row-edit-input" data-col-index="${index}" value="${escapeHtml(row[index] ?? "")}">
				</label>`
		)
		.join("");

	const overlay = document.createElement("div");
	overlay.className = "row-edit-overlay";
	overlay.innerHTML = `
		<div class="row-edit-popup" role="dialog" aria-modal="true" aria-label="행 편집">
			<header class="row-edit-header">행 편집</header>
			<div class="row-edit-body">${fieldsHtml}</div>
			<footer class="row-edit-footer">
				<button type="button" class="row-edit-cancel">취소</button>
				<button type="button" class="row-edit-save">저장</button>
			</footer>
		</div>
	`;
	document.body.append(overlay);

	overlay.addEventListener("click", (event) => {
		if (event.target === overlay) {
			closeRowEditPopup();
		} else if (event.target.closest(".row-edit-cancel")) {
			closeRowEditPopup();
			setSelectedCell();
		} else if (event.target.closest(".row-edit-save")) {
			saveRowEditPopup(rowIndex);
		}
	});
	overlay.addEventListener("keydown", (event) => {
		if (event.key === "Escape") {
			closeRowEditPopup();
		} else if (event.key === "Enter" && event.target.classList.contains("row-edit-input")) {
			event.preventDefault();
			saveRowEditPopup(rowIndex);
		}
	});

	const focusInput = overlay.querySelector(`.row-edit-input[data-col-index="${focusColIndex}"]`);
	(focusInput ?? overlay.querySelector(".row-edit-input"))?.select();
}

function saveRowEditPopup(rowIndex) {
	const row = state.sheetRowsByName[state.activeSheetName]?.[rowIndex];
	if (row) {
		document.querySelectorAll(".row-edit-input").forEach((input) => {
			row[Number(input.dataset.colIndex)] = input.value.trim();
		});
	}
	closeRowEditPopup();
	renderTable();
}

function closeRowEditPopup() {
	document.querySelector(".row-edit-overlay")?.remove();
}

function makePopupDraggable(overlay) {
	const popup = overlay.querySelector(".row-edit-popup");
	const handle = popup.querySelector(".row-edit-header");
	const position = { x: 0, y: 0 };
	let drag = null;
	handle.style.cursor = "move";
	handle.style.userSelect = "none";
	handle.addEventListener("pointerdown", (event) => {
		if (event.button !== 0) {
			return;
		}
		drag = { pointerX: event.clientX, pointerY: event.clientY, x: position.x, y: position.y };
		handle.setPointerCapture(event.pointerId);
	});
	handle.addEventListener("pointermove", (event) => {
		if (!drag) {
			return;
		}
		position.x = drag.x + event.clientX - drag.pointerX;
		position.y = drag.y + event.clientY - drag.pointerY;
		popup.style.transform = `translate(${position.x}px, ${position.y}px)`;
	});
	const endDrag = () => {
		drag = null;
	};
	handle.addEventListener("pointerup", endDrag);
	handle.addEventListener("pointercancel", endDrag);
}

const SPEC_GROUPS = [
	[
		{ label: "20FT", code: "20" },
		{ label: "40FT", code: "40" },
		{ label: "LCL", code: "L" },
	],
	[
		{ label: "Plt", code: "P" },
		{ label: "Bulk", code: "B" },
	],
];

function buildSpecFieldHtml(label, value) {
	const stored = String(value ?? "");
	const groupsHtml = SPEC_GROUPS.map(
		(options, index) => `<div class="spec-option-group">${options
			.map(
				(option) =>
					`<label><input type="radio" name="spec-group${index + 1}" value="${escapeHtml(option.code)}"${stored.includes(option.code) || stored.includes(option.label) ? " checked" : ""}> ${escapeHtml(option.label)}</label>`
			)
			.join("")}</div>`
	).join("");
	return `
				<div class="row-edit-field spec-field" data-key="spec">
					<span class="row-edit-label">${escapeHtml(label)}</span>
					${groupsHtml}
				</div>`;
}

function readSpecField(root) {
	return SPEC_GROUPS.map((_, index) => root.querySelector(`input[name="spec-group${index + 1}"]:checked`)?.value ?? "").join("");
}

function getEmptySpecGroupLabels(spec) {
	const value = String(spec ?? "");
	return SPEC_GROUPS.filter((options) => !options.some((option) => value.includes(option.code)))
		.map((options) => `Spec(${options.map((option) => option.label).join("/")})`);
}

function getScheduleFieldOptions(key, consignee = "") {
	const values = new Set();
	Object.values(state.scheduleRecordsByMonth).forEach((records) => {
		records.forEach((record) => {
			if (consignee && String(record.consignee ?? "").trim() !== consignee) {
				return;
			}
			const value = String(record[key] ?? "").trim();
			if (value) {
				values.add(value);
			}
		});
	});
	return [...values].sort((a, b) => a.localeCompare(b, "ko"));
}

const DESCRIPTION_PLACEHOLDER = "품명 버튼 클릭시 직접 입력 가능";

function buildSelectOptionsHtml(options, value, placeholder = "선택") {
	return [
		`<option value="">${escapeHtml(placeholder)}</option>`,
		...options.map(
			(option) => `<option value="${escapeHtml(option)}"${option === value ? " selected" : ""}>${escapeHtml(option)}</option>`
		)
	].join("");
}

function buildTextControlHtml(key, value) {
	return `<input type="text" class="row-edit-input" data-key="${escapeHtml(key)}" value="${escapeHtml(value)}">`;
}

function buildSelectInputHtml(label, key, value, options) {
	const selectOptions = value && !options.includes(value) ? [...options, value] : options;
	return `
				<div class="row-edit-field">
					<span class="row-edit-label">${escapeHtml(label)}</span>
					<div class="select-input-controls">
						<select class="row-edit-select" data-key="${escapeHtml(key)}">${buildSelectOptionsHtml(selectOptions, value)}</select>
						<button type="button" class="row-edit-toggle" aria-pressed="false">직접</button>
					</div>
				</div>`;
}

function getLinkedFieldOptions(overlay, key) {
	const consignee = key === "description" ? overlay.querySelector('[data-key="consignee"]')?.value.trim() ?? "" : "";
	if (key === "description" && consignee && overlay.classList.contains("new-record-overlay")) {
		return consigneeDescriptionCache.get(consignee) ?? [];
	}
	return getScheduleFieldOptions(key, consignee);
}

function toggleSelectInput(toggleButton, overlay) {
	const container = toggleButton.parentElement;
	const control = container.querySelector(".row-edit-select, .row-edit-input");
	const key = control.dataset.key;
	const value = control.value.trim();
	const isInputMode = control.matches("input");
	const template = document.createElement("template");
	if (isInputMode) {
		const options = getLinkedFieldOptions(overlay, key);
		const placeholder = key === "description" ? DESCRIPTION_PLACEHOLDER : "선택";
		template.innerHTML = `<select class="row-edit-select" data-key="${escapeHtml(key)}">${buildSelectOptionsHtml(options, options.includes(value) ? value : "", placeholder)}</select>`;
	} else {
		template.innerHTML = buildTextControlHtml(key, value);
	}
	const nextControl = template.content.firstElementChild;
	control.replaceWith(nextControl);
	if (!isInputMode) {
		nextControl.focus();
	}
	toggleButton.setAttribute("aria-pressed", String(!isInputMode));
	if (!toggleButton.classList.contains("row-edit-label")) {
		toggleButton.textContent = isInputMode ? "직접" : "선택";
	}
}

function refreshDescriptionOptions(overlay, preserveCurrent = false) {
	const descriptionSelect = overlay.querySelector('select.row-edit-select[data-key="description"]');
	if (!descriptionSelect) {
		return;
	}
	const currentValue = descriptionSelect.value;
	const options = getLinkedFieldOptions(overlay, "description");
	if (preserveCurrent && currentValue && !options.includes(currentValue)) {
		options.push(currentValue);
	}
	const selectedValue = options.includes(currentValue) ? currentValue : "";
	descriptionSelect.innerHTML = buildSelectOptionsHtml(options.sort((a, b) => a.localeCompare(b, "ko")), selectedValue, DESCRIPTION_PLACEHOLDER);
}

function isWeekendDateString(dateString) {
	const day = parseDateString(dateString).getDay();
	return day === 0 || day === 6;
}

function nextBusinessDateString(dateString) {
	let result = dateString;
	while (isWeekendDateString(result)) {
		result = shiftDateString(result, 1);
	}
	return result;
}

function getQuickDateOptions() {
	const today = getTodayDateString();
	const tomorrow = shiftDateString(today, 1);
	const dayAfterTomorrow = shiftDateString(today, 2);
	const first = nextBusinessDateString(tomorrow);
	const second = nextBusinessDateString(shiftDateString(first, 1));
	return [
		{ label: first === tomorrow ? "내일" : "다음 영업일", date: first },
		{ label: second === dayAfterTomorrow ? "내일모레" : "그 다음 영업일", date: second }
	];
}

function buildDateFieldHtml(label, value) {
	const quickButtonsHtml = getQuickDateOptions()
		.map((quick) => `<button type="button" class="date-quick-btn" data-date="${quick.date}" title="${quick.label} ${quick.date}">${parseDateString(quick.date).getDate()}</button>`)
		.join("");
	return `
				<div class="row-edit-field date-field">
					<span class="row-edit-label date-label" data-default-label="${escapeHtml(label)}">${escapeHtml(value || label)}</span>
					<div class="date-input-controls">
						<input type="date" class="row-edit-input" data-key="date" value="${escapeHtml(value)}">
						${quickButtonsHtml}
						<button type="button" class="date-undecided-btn">미정</button>
					</div>
				</div>`;
}

function syncDateLabel(dateInput) {
	delete dateInput.closest(".row-edit-overlay")?.dataset.undecidedDate;
	const labelEl = dateInput.closest(".date-field").querySelector(".date-label");
	labelEl.textContent = dateInput.value || labelEl.dataset.defaultLabel;
}

function buildBlFieldHtml(label, value) {
	return `
				<div class="row-edit-field bl-field">
					<span class="row-edit-label">${escapeHtml(label)}</span>
					<div class="bl-input-controls">
						<input type="text" class="row-edit-input" data-key="bl" value="${escapeHtml(value)}">
						<button type="button" class="bl-lookup-button bl-container-button">컨테이너</button>
						<button type="button" class="bl-lookup-button bl-full-button">전체내역</button>
					</div>
				</div>`;
}

const CARGO_TRACKING_PROXY_URL = "https://asia-northeast3-fine-bondedwarehouse.cloudfunctions.net/cargoTracking";

const CARGO_TRACKING_LABELS = {
	mblNo: "B/L번호(마스터)",
	hblNo: "B/L번호(하우스)",
	blYy: "B/L년도",
	cargNo: "화물관리번호",
	prgsDt: "처리일시",
	prgsStts: "진행상태",
	csclPrgsStts: "통관진행상태",
	shedNm: "장치장",
	shedSgnNm: "장치장",
	ntceInfo: "안내",
	shipNm: "선박명",
	vslNm: "선박명",
	etprsNm: "업체명"
};

function cargoTrackingLabel(tagName) {
	return CARGO_TRACKING_LABELS[tagName] || tagName;
}

function buildCargoTrackingResultHtml(xmlText) {
	const xml = new DOMParser().parseFromString(xmlText, "application/xml");
	const records = Array.from(xml.documentElement.children).filter((el) => el.children.length > 0);
	if (!records.length) {
		const notice = xml.querySelector("ntceInfo")?.textContent || "조회 결과가 없습니다.";
		return `<p class="notice">${escapeHtml(notice)}</p>`;
	}

	const valuesByTag = new Map();
	records.forEach((record) => {
		Array.from(record.children).forEach((field) => {
			if (!valuesByTag.has(field.tagName)) {
				valuesByTag.set(field.tagName, new Set());
			}
			valuesByTag.get(field.tagName).add(field.textContent.trim());
		});
	});

	const headerTags = [];
	const columnTags = [];
	valuesByTag.forEach((values, tagName) => {
		if (records.length > 1 && values.size === 1) {
			headerTags.push(tagName);
		} else {
			columnTags.push(tagName);
		}
	});

	const getText = (record, tagName) => record.getElementsByTagName(tagName)[0]?.textContent.trim() ?? "";
	const headerRecord = records[0];
	const headerHtml = headerTags.length
		? `<table class="cargo-header">${headerTags.map((tagName) => `<tr><th>${escapeHtml(cargoTrackingLabel(tagName))}</th><td>${escapeHtml(getText(headerRecord, tagName))}</td></tr>`).join("")}</table>`
		: "";

	const sortKey = columnTags.includes("prgsDt") ? "prgsDt" : null;
	const sortedRecords = sortKey
		? [...records].sort((a, b) => getText(b, sortKey).localeCompare(getText(a, sortKey)))
		: records;
	const columnHead = columnTags.map((tagName) => `<th>${escapeHtml(cargoTrackingLabel(tagName))}</th>`).join("");
	const bodyRows = sortedRecords.map((record) => {
		const cells = columnTags.map((tagName) => `<td>${escapeHtml(getText(record, tagName))}</td>`).join("");
		return `<tr>${cells}</tr>`;
	}).join("");
	const progressHtml = columnTags.length
		? `<h3>화물 진행 이력</h3><table class="cargo-progress"><thead><tr>${columnHead}</tr></thead><tbody>${bodyRows}</tbody></table>`
		: "";

	return `${headerHtml}${progressHtml}`;
}

const CARGO_TRACKING_STYLE = `
	body { font-family: "Malgun Gothic", sans-serif; margin: 24px; color: #222; font-size: 22.4px; }
	h2 { border-bottom: 2px solid #1e4e8c; padding-bottom: 6px; color: #1e4e8c; }
	h3 { margin: 20px 0 8px; color: #1e4e8c; }
	table { border-collapse: collapse; width: 100%; }
	.cargo-header th { width: 180px; text-align: left; background: #eef3fa; }
	.cargo-header th, .cargo-header td, .cargo-progress th, .cargo-progress td { border: 1px solid #c8d3e3; padding: 6px 10px; }
	.cargo-progress thead th { background: #1e4e8c; color: #fff; text-align: center; }
	.cargo-progress tbody tr:nth-child(even) { background: #f7f9fc; }
	.notice { color: #b00020; }
`;

const CARGO_YEAR_DIALOG_STYLE = `
	.cargo-year-dialog { border: 1px solid #c8d3e3; border-radius: 8px; padding: 20px 24px; min-width: 240px; }
	.cargo-year-dialog h3 { margin: 0 0 12px; }
	.cargo-year-select { width: 100%; padding: 6px; font-size: 22.4px; }
	.cargo-year-actions { display: flex; justify-content: flex-end; gap: 8px; margin-top: 16px; }
`;
document.head.insertAdjacentHTML("beforeend", `<style>${CARGO_YEAR_DIALOG_STYLE}</style>`);

function buildCargoPrefill(xmlText, blNo) {
	const xml = new DOMParser().parseFromString(xmlText, "application/xml");
	const block = xml.getElementsByTagName("cargCsclPrgsInfoQryVo")[0] ?? xml.documentElement;
	const pick = (...tagNames) => {
		for (const tagName of tagNames) {
			const text = block.getElementsByTagName(tagName)[0]?.textContent.trim();
			if (text) {
				return text;
			}
		}
		return "";
	};
	return {
		bl: blNo,
		container: pick("cntrNo"),
		description: pick("prnm", "prnM")
	};
}

const CARGO_INFO_TIMEOUT_MS = 20000;

async function fetchCargoTrackingXml(blNo, blYy = "") {
	if (!blNo) {
		throw new Error("BL 번호를 입력해 주세요.");
	}
	const yearParam = blYy ? `&blYy=${encodeURIComponent(blYy)}` : "";
	let response;
	try {
		response = await fetch(`${CARGO_TRACKING_PROXY_URL}?blNo=${encodeURIComponent(blNo)}${yearParam}`, {
			signal: AbortSignal.timeout(CARGO_INFO_TIMEOUT_MS)
		});
	} catch (error) {
		if (error.name === "TimeoutError") {
			throw new Error(`화물정보 조회 시간이 ${CARGO_INFO_TIMEOUT_MS / 1000}초를 초과했습니다.`);
		}
		throw error;
	}
	if (!response.ok) {
		throw new Error(`API 응답 오류 (${response.status})`);
	}
	return response.text();
}

async function fetchPckGcntByBl(blNos) {
	const uniqueBls = [...new Set(blNos.map((bl) => String(bl ?? "").trim()).filter(Boolean))];
	const result = new Map();
	await Promise.all(uniqueBls.map(async (blNo) => {
		try {
			const xml = new DOMParser().parseFromString(await fetchCargoTrackingXml(blNo), "application/xml");
			const pckGcnt = xml.getElementsByTagName("pckGcnt")[0]?.textContent.trim();
			if (pckGcnt) {
				result.set(blNo, pckGcnt);
			}
		} catch (error) {
			console.warn(`화물조회 실패 (${blNo})`, error);
		}
	}));
	return result;
}

async function openCargoTrackingWindow(blNo, blYy = "") {
	const win = window.open("", "_blank");
	if (!win) {
		alert("팝업이 차단되었습니다. 팝업을 허용해 주세요.");
		return;
	}
	win.document.title = `화물진행 정보 ${blNo}`;
	win.document.head.innerHTML = `<meta charset="utf-8"><style>${CARGO_TRACKING_STYLE}</style>`;
	win.document.body.innerHTML = "<p>화물진행 정보를 조회하는 중...</p>";
	try {
		const xmlText = await fetchCargoTrackingXml(blNo, blYy);
		win.document.body.innerHTML = `<h2>화물진행 정보: ${escapeHtml(blNo)}</h2>${buildCargoTrackingResultHtml(xmlText)}`;
	} catch (error) {
		win.document.body.innerHTML = `<p class="notice">${escapeHtml(error.message)}</p>`;
	}
}


function askCargoTrackingYear(message = "") {
	return new Promise((resolve) => {
		const currentYear = new Date().getFullYear();
		const years = [currentYear + 1, currentYear, currentYear - 1, currentYear - 2];
		const dialog = document.createElement("dialog");
		dialog.className = "cargo-year-dialog";
		dialog.innerHTML = `
			<form method="dialog">
				<h3>조회 년도 선택</h3>
				${message ? `<p class="cargo-year-message">${escapeHtml(message)}</p>` : ""}
				<select class="cargo-year-select">
					${years.map((year) => `<option value="${year}"${year === currentYear ? " selected" : ""}>${year}년</option>`).join("")}
				</select>
				<div class="cargo-year-actions">
					<button type="button" data-action="cancel">취소</button>
					<button type="button" data-action="confirm">확인</button>
				</div>
			</form>`;
		document.body.appendChild(dialog);
		const finish = (value) => {
			dialog.close();
			dialog.remove();
			resolve(value);
		};
		dialog.querySelector('[data-action="confirm"]').addEventListener("click", () => {
			finish(dialog.querySelector(".cargo-year-select").value);
		});
		dialog.querySelector('[data-action="cancel"]').addEventListener("click", () => finish(null));
		dialog.addEventListener("cancel", (event) => {
			event.preventDefault();
			finish(null);
		});
		dialog.showModal();
	});
}

function mapContainerSpec(containerSpec) {
	if (containerSpec.includes("22GP")) {
		return "20FT";
	}
	if (containerSpec.includes("44GP")) {
		return "40FT";
	}
	return "LCL";
}

function parseContainerInfo(xmlText) {
	const xml = new DOMParser().parseFromString(xmlText, "application/xml");
	return [...xml.getElementsByTagName("cntrQryBrkdQryVo")].map((node) => {
		const pick = (tagName) => node.getElementsByTagName(tagName)[0]?.textContent.trim() ?? "";
		return {
			containerNo: pick("cntrNo"),
			sealNo: pick("cntrSelgNo1"),
			containerSpec: pick("cntrStszCd")
		};
	});
}

document.addEventListener("click", (event) => {
	const containerButton = event.target.closest(".bl-container-button");
	if (containerButton) {
		extractBlPrefill(containerButton, true);
		return;
	}
	const fullButton = event.target.closest(".bl-full-button");
	if (fullButton) {
		extractBlPrefill(fullButton, false);
		return;
	}

async function extractBlPrefill(button, containerOnly) {
	const overlay = button.closest(".row-edit-overlay");
	const blNo = button.closest(".bl-field").querySelector('[data-key="bl"]').value.trim();
	const blYy = await askCargoTrackingYear(
		containerOnly
			? "Container 번호를 조회합니다."
			: "전체 내역을 조회합니다."
	);
	if (!blYy) {
		return;
	}
	try {
		const xmlText = await fetchCargoTrackingXml(blNo, blYy);
		const prefill = buildCargoPrefill(xmlText, blNo);
		const doc = new DOMParser().parseFromString(xmlText, "application/xml");
		const cargMtNo = doc.getElementsByTagName("cargMtNo")[0]?.textContent.trim();
		const containerXml = doc.getElementsByTagName("containerInfoXml")[0]?.textContent ?? "";
		const containers = containerXml ? parseContainerInfo(containerXml) : [];
		if (!cargMtNo) {
			console.warn("cargMtNo를 찾지 못해 컨테이너 정보를 조회하지 않았습니다.");
		}
		console.log("컨테이너 정보", containers);
		const containerValue = containers.length > 1
			? String(containers.length)
			: containers[0]?.containerNo || prefill.container || "";
		if (containerOnly) {
			const containerField = (overlay ?? document).querySelector('[data-key="container"]');
			if (containerValue && containerField) {
				containerField.value = containerValue;
				containerField.dispatchEvent(new Event("input", { bubbles: true }));
				containerField.dispatchEvent(new Event("change", { bubbles: true }));
			}
			showToast(containerValue ? "Container 번호를 입력했습니다." : "Container 정보가 없습니다.", 3000);
			return;
		}
		const finalPrefill = Object.assign(prefill, {
			containers,
			spec: containers[0] ? mapContainerSpec(containers[0].containerSpec) : "",
			container: containerValue,
			count: containers.length === 1 ? containers[0].sealNo : ""
		});
		if (overlay) {
			overlay.querySelectorAll("[data-key]").forEach((field) => {
				const key = field.dataset.key;
				if (key === "bl" || key === "date") {
					return;
				}
				if (field.type === "radio" || field.type === "checkbox") {
					field.checked = false;
				} else {
					field.value = "";
				}
			});
			applyNewRecordPrefill(overlay, finalPrefill);
		} else {
			openNewRecordPopup(finalPrefill);
		}
	} catch (error) {
		alert(`화물진행 정보 조회 실패: ${error.message}`);
	}
}

	const cell = event.target.closest("#schedule-tbody td");
	if (!cell) {
		return;
	}
	const headerKeys = Array.from(app.querySelectorAll(".schedule-table thead th")).map((th) => th.dataset.key || "");
	if (headerKeys[cell.cellIndex] !== "bl") {
		return;
	}
	const record = state.scheduleRowRecords.get(cell.parentElement.dataset.path);
	const blNo = String(record?.bl ?? "").trim();
	if (!blNo) {
		return;
	}
	const blYy = /^\d{4}/.test(record.date ?? "") ? record.date.slice(0, 4) : "";
	openCargoTrackingWindow(blNo, blYy);
});

function buildScheduleFieldHtml(key, label, value, { descriptionPicker = false } = {}) {
	if (key === "spec") {
		return buildSpecFieldHtml(label, value);
	}
	if (key === "date") {
		return buildDateFieldHtml(label, value);
	}
	if (key === "bl") {
		return buildBlFieldHtml(label, value);
	}
	if (key === "description" && descriptionPicker) {
		return `
				<div class="row-edit-field">
					<div class="select-input-controls">
						<button type="button" class="row-edit-toggle row-edit-label" aria-pressed="false">${escapeHtml(label)}</button>
						<select class="row-edit-select" data-key="description">${buildSelectOptionsHtml(getScheduleFieldOptions(key), value, DESCRIPTION_PLACEHOLDER)}</select>
					</div>
				</div>`;
	}
	if (key === "consignee" || key === "description") {
		return buildSelectInputHtml(label, key, value, getScheduleFieldOptions(key));
	}
	return `
				<label class="row-edit-field">
					<span class="row-edit-label">${escapeHtml(label)}</span>
					<input type="text" class="row-edit-input" data-key="${escapeHtml(key)}" value="${escapeHtml(value)}">
				</label>`;
}

function buildQuantityRowHtml(pqty, incargo, extraHtml = "") {
	const [, eaValue = ""] = String(incargo ?? "").match(/^(\d*)([GN]?)$/) ?? [];
	return `
				<div class="row-edit-field quantity-field">
					<label class="quantity-part">
						<input type="text" inputmode="numeric" class="row-edit-input qty-input" data-key="Pqty" value="${escapeHtml(pqty ?? "")}">
						<span class="row-edit-label">Plt</span>
					</label>
					<label class="quantity-part">
						<input type="text" inputmode="numeric" class="row-edit-input qty-input" data-key="incargo" value="${escapeHtml(eaValue)}">
						<span class="row-edit-label">Ea</span>
					</label>
					${extraHtml}
				</div>`;
}

function buildIncargoUnitHtml(incargo) {
	const unit = String(incargo ?? "").match(/[GN]$/)?.[0] ?? "";
	return `
					<div class="incargo-unit-group">
						<label><input type="radio" name="incargo-unit" value="G"${unit === "G" ? " checked" : ""}> G</label>
						<label><input type="radio" name="incargo-unit" value="N"${unit === "N" ? " checked" : ""}> N</label>
					</div>`;
}

const DES_GROUP_KEYS = new Set(["description", "Pqty", "incargo"]);
const DES_GROUP_LABELS = new Set(["Layout"]);
const DES_GROUP_PLACEHOLDER = "%%DES_GROUP%%";

function buildFieldsWithQuantityHtml(getValue, { descriptionPicker = false } = {}) {
	const groupParts = [];
	const parts = [];
	let quantityAdded = false;
	let quantityIndex = -1;
	let layoutHtml = "";
	const fieldHtml = (key, label) => buildScheduleFieldHtml(key, label, getValue(key), { descriptionPicker });
	Array.from(app.querySelectorAll(".schedule-table thead th[data-key]")).forEach((th) => {
		const key = th.dataset.key;
		const label = th.textContent.trim();
		if (QUANTITY_KEYS.has(key)) {
			if (quantityAdded) {
				return;
			}
			quantityAdded = true;
			quantityIndex = groupParts.length;
			groupParts.push("");
		} else if (label === "Layout") {
			layoutHtml += fieldHtml(key, label);
		} else if (key === "description") {
			const descriptionHtml = fieldHtml(key, label);
			groupParts.push(descriptionHtml.replace('<div class="row-edit-field">', '<div class="row-edit-field description-unit-field">').replace(/<\/div>\s*$/, `${buildIncargoUnitHtml(getValue("incargo"))}</div>`));
		} else if (DES_GROUP_KEYS.has(key) || DES_GROUP_LABELS.has(label)) {
			groupParts.push(fieldHtml(key, label));
		} else {
			parts.push(fieldHtml(key, label));
			return;
		}
		if (!parts.includes(DES_GROUP_PLACEHOLDER)) {
			parts.push(DES_GROUP_PLACEHOLDER);
		}
	});
	if (!quantityAdded) {
		quantityIndex = groupParts.length;
		groupParts.push("");
	}
	groupParts[quantityIndex] = buildQuantityRowHtml(getValue("Pqty"), getValue("incargo"), layoutHtml);
	if (!parts.includes(DES_GROUP_PLACEHOLDER)) {
		parts.push(DES_GROUP_PLACEHOLDER);
	}
	const groupHtml = `
				<div class="des-group" id="desGroup">
					<div class="des-group-body">${groupParts.join("")}</div>
				</div>`;
	return parts.join("").replace(DES_GROUP_PLACEHOLDER, groupHtml);
}

function bindScheduleFieldEvents(overlay) {
	overlay.addEventListener("input", (event) => {
		if (event.target.matches(".qty-input")) {
			event.target.value = event.target.value.replace(/\D/g, "");
		}
	});
	overlay.addEventListener("change", (event) => {
		if (event.target.dataset.key === "consignee") {
			refreshNewRecordDescriptions(overlay).catch((error) => console.error("품명 목록 로드 실패", error));
		}
		if (event.target.dataset.key === "description" && overlay.classList.contains("new-record-overlay")) {
			applyDescriptionRefToNewRecord(overlay).catch((error) => console.error("품명 정보 로드 실패", error));
		}
		if (event.target.matches('input[type="date"]')) {
			syncDateLabel(event.target);
		}
	});
	overlay.addEventListener("click", (event) => {
		const groupToggle = event.target.closest(".des-group-toggle");
		if (groupToggle) {
			refreshNewRecordDescriptions(overlay)
				.catch((error) => console.error("품명 목록 로드 실패", error))
				.finally(() => openItemTablePopup(overlay));
			return;
		}
		const toggleButton = event.target.closest(".row-edit-toggle");
		if (toggleButton) {
			toggleSelectInput(toggleButton, overlay);
			return;
		}
		const quickButton = event.target.closest(".date-quick-btn");
		if (quickButton) {
			const dateInput = quickButton.closest(".date-input-controls").querySelector('input[type="date"]');
			dateInput.value = quickButton.dataset.date;
			syncDateLabel(dateInput);
			return;
		}
		const undecidedButton = event.target.closest(".date-undecided-btn");
		if (undecidedButton) {
			const dateField = undecidedButton.closest(".date-field");
			dateField.querySelector('input[type="date"]').value = "";
			dateField.querySelector(".date-label").textContent = UNDECIDED_DATE;
			overlay.dataset.undecidedDate = "true";
		}
	});
	refreshDescriptionOptions(overlay, true);
}

function collectFormValues(overlay) {
	const values = Object.fromEntries(
		Array.from(overlay.querySelectorAll(".row-edit-input[data-key], .row-edit-select[data-key]")).map((field) => [field.dataset.key, field.value.trim()])
	);
	if (overlay.querySelector(".spec-field")) {
		values.spec = readSpecField(overlay);
	}
	const unit = overlay.querySelector('input[name="incargo-unit"]:checked');
	if (overlay.querySelector(".quantity-field") && values.incargo && unit) {
		values.incargo += unit.value;
	}
	if (overlay.dataset.undecidedDate === "true") {
		values.date = UNDECIDED_DATE;
	}
	return values;
}

const OPTIONAL_NEW_RECORD_KEYS = new Set(["layout", "remark"]);
// Empty values for these keys are saved as the string "undefined" instead of blocking the save.
const UNDEFINED_FALLBACK_KEYS = ["container", "count"];
const QUANTITY_KEYS = new Set(["Pqty", "incargo"]);

function applyUndefinedFallback(record) {
	const next = { ...record };
	if (record.date !== UNDECIDED_DATE) {
		return next;
	}
	UNDEFINED_FALLBACK_KEYS.forEach((key) => {
		if (!String(next[key] ?? "").trim()) {
			next[key] = "undefined";
		}
	});
	return next;
}

function applyNewRecordPrefill(overlay, prefill) {
	const specCode = SPEC_GROUPS[0].find((option) => option.label === prefill.spec)?.code;
	if (specCode) {
		const radio = overlay.querySelector(`input[name="spec-group1"][value="${specCode}"]`);
		if (radio) {
			radio.checked = true;
		}
	}
	if (prefill.description) {
		const descriptionToggle = overlay.querySelector('[data-key="description"]')?.parentElement.querySelector(".row-edit-toggle");
		if (descriptionToggle) {
			toggleSelectInput(descriptionToggle, overlay);
		}
	}
	const setPrefilledValue = (key, value) => {
		const control = overlay.querySelector(`[data-key="${key}"]`);
		if (control && value) {
			control.value = value;
		}
	};
	setPrefilledValue("container", prefill.container);
	setPrefilledValue("description", prefill.description);
	setPrefilledValue("count", prefill.count);
	if (prefill.containers) {
		overlay.cargoContainers = prefill.containers;
		const saveButton = overlay.querySelector(".new-record-save");
		if (saveButton) {
			saveButton.textContent = prefill.containers.length > 1 ? `${prefill.containers.length}저장` : "저장";
		}
	}
}

function buildItemDescriptionControlHtml(value, descriptionOptions, textMode) {
	if (textMode) {
		return `<input type="text" class="row-edit-input" data-item="description" value="${escapeHtml(value)}">`;
	}
	const options = value && !descriptionOptions.includes(value) ? [...descriptionOptions, value] : descriptionOptions;
	return `<select class="row-edit-select" data-item="description">${buildSelectOptionsHtml(options, value)}</select>`;
}

function buildItemRowHtml(values, descriptionOptions = [], textMode = false) {
	const unitOptions = ["G", "N"]
		.map((unit) => `<option value="${unit}"${unit === values.unit ? " selected" : ""}>${unit}</option>`)
		.join("");
	return `
		<tr>
			<td>${buildItemDescriptionControlHtml(values.description, descriptionOptions, textMode)}</td>
			<td><input type="text" inputmode="numeric" class="row-edit-input qty-input" data-item="Pqty" value="${escapeHtml(values.Pqty)}"></td>
			<td><input type="text" inputmode="numeric" class="row-edit-input qty-input" data-item="incargo" value="${escapeHtml(values.incargo)}"></td>
			<td><select class="row-edit-select" data-item="unit">${unitOptions}</select></td>
			<th>Layout</th>
		</tr>`;
}

function collectItemTableRecords(overlay) {
	const rows = document.querySelectorAll(".item-table-popup .item-table tbody tr");
	if (!rows.length) {
		return [];
	}
	const form = collectFormValues(overlay);
	return Array.from(rows, (row) => {
		const value = (name) => row.querySelector(`[data-item="${name}"]`)?.value.trim() ?? "";
		const ea = value("incargo");
		return { ...form, description: value("description"), Pqty: value("Pqty"), incargo: ea ? `${ea}${value("unit")}` : "" };
	});
}

function openItemTablePopup(parentOverlay) {
	document.querySelector(".item-table-overlay")?.remove();
	const parentPopup = parentOverlay.querySelector(".new-record-popup");
	const pick = (selector, fallback = "") => parentOverlay.querySelector(selector)?.value ?? fallback;
	const descriptionOptions = getLinkedFieldOptions(parentOverlay, "description");
	const firstRow = {
		description: pick('[data-key="description"]'),
		Pqty: pick('[data-key="Pqty"]'),
		incargo: pick('[data-key="incargo"]'),
		unit: parentOverlay.querySelector('input[name="incargo-unit"]:checked')?.value ?? "G"
	};

	const overlay = document.createElement("div");
	overlay.className = "row-edit-overlay item-table-overlay";
	overlay.innerHTML = `
		<div class="row-edit-popup item-table-popup" role="dialog" aria-label="품목추가">
			<header class="row-edit-header">품목추가</header>
			<div class="row-edit-body">
				<table class="item-table">
					<thead><tr><th><button type="button" class="item-description-header-btn">품명</button></th><th>Plt</th><th>Ea</th><th>G/N</th><th>Layout</th></tr></thead>
					<tbody>${buildItemRowHtml(firstRow, descriptionOptions)}</tbody>
				</table>
				<div class="item-table-actions">
					<button type="button" class="item-row-add">행 추가</button>
					<button type="button" class="item-row-remove">삭제</button>
				</div>
			</div>
			<footer class="row-edit-footer">
				<button type="button" class="item-table-close">닫기</button>
			</footer>
		</div>
	`;
	document.body.append(overlay);
	const consigneeValue = () => parentOverlay.querySelector('[data-key="consignee"]')?.value.trim() ?? "";
	applyDescriptionRefToItemRow(overlay.querySelector("tbody tr"), consigneeValue()).catch((error) => console.error("품명 정보 로드 실패", error));

	const popup = overlay.querySelector(".item-table-popup");
	const gap = 12;
	const shift = (popup.offsetWidth + gap) / 2;
	parentPopup.style.position = "relative";
	parentPopup.style.left = `-${shift}px`;
	const rect = parentPopup.getBoundingClientRect();
	popup.style.left = `${rect.right + gap}px`;
	popup.style.top = `${rect.top}px`;

	const tbody = overlay.querySelector(".item-table tbody");
	const closeItemPopup = () => {
		parentPopup.style.left = "";
		parentPopup.style.position = "";
		overlay.remove();
	};
	overlay.addEventListener("click", (event) => {
		if (event.target.closest(".item-description-header-btn")) {
			const textMode = overlay.dataset.descMode !== "text";
			overlay.dataset.descMode = textMode ? "text" : "select";
			event.target.closest(".item-description-header-btn").setAttribute("aria-pressed", String(textMode));
			tbody.querySelectorAll('[data-item="description"]').forEach((control) => {
				const template = document.createElement("template");
				template.innerHTML = buildItemDescriptionControlHtml(control.value.trim(), descriptionOptions, textMode);
				control.replaceWith(template.content.firstElementChild);
			});
		} else if (event.target.closest(".item-row-add")) {
			tbody.insertAdjacentHTML("beforeend", buildItemRowHtml({ description: "", Pqty: "", incargo: "", unit: "G" }, descriptionOptions, overlay.dataset.descMode === "text"));
		} else if (event.target.closest(".item-row-remove")) {
			tbody.querySelector("tr:last-child")?.remove();
		} else if (event.target.closest(".item-table-close")) {
			closeItemPopup();
		}
	});
	overlay.addEventListener("input", (event) => {
		if (event.target.matches(".qty-input")) {
			event.target.value = event.target.value.replace(/\D/g, "");
		}
	});
	overlay.addEventListener("change", (event) => {
		if (event.target.dataset.item === "description") {
			applyDescriptionRefToItemRow(event.target.closest("tr"), consigneeValue()).catch((error) => console.error("품명 정보 로드 실패", error));
		}
	});
}

const BULK_REGISTER_COLUMNS = [
	{ key: "date", label: "입고요청일" },
	{ key: "consignee", label: "화 주" },
	{ key: "container", label: "Container" },
	{ key: "bl", label: "B/L NO" },
	{ key: "count", label: "차순" },
	{ key: "spec", label: "컨테이너유형" },
	{ key: "description", label: "품명" },
	{ key: "Pqty", label: "Plt" },
	{ key: "incargo", label: "Ea" },
	{ key: "layout", label: "Layout" },
	{ key: "remark", label: "비고" }
];

// Pasted Date may be a day only ("15(월)") and is placed into the given year/month.
function toBulkRegisterDate(value, year, month) {
	const cleaned = value.replace(/\(.*?\)/g, "").trim();
	return /^\d{1,2}$/.test(cleaned) ? `${year}-${month}-${cleaned.padStart(2, "0")}` : cleaned;
}

// Parses tab-separated rows (e.g. copied from Excel) in BULK_REGISTER_COLUMNS order.
// A leading "Date" header row is skipped. Returns { records, errors }.
function parseBulkRegisterText(text, year, month) {
	const records = [];
	const errors = [];
	text.split(/\r?\n/).forEach((line, lineIndex) => {
		if (!line.trim()) {
			return;
		}
		const cells = line.split("\t").map((cell) => cell.trim());
		if (lineIndex === 0 && cells[0] === "Date") {
			return;
		}
		const lineNo = lineIndex + 1;
		if (cells.length > BULK_REGISTER_COLUMNS.length) {
			errors.push(`${lineNo}행: 열이 ${BULK_REGISTER_COLUMNS.length}개를 초과합니다.`);
			return;
		}
		const record = Object.fromEntries(BULK_REGISTER_COLUMNS.map(({ key }, index) => [key, cells[index] ?? ""]));
		const emptyLabels = BULK_REGISTER_COLUMNS
			.filter(({ key }) => !OPTIONAL_NEW_RECORD_KEYS.has(key) && !record[key])
			.map(({ label }) => label);
		if (emptyLabels.length) {
			errors.push(`${lineNo}행: 공란 항목 - ${emptyLabels.join(", ")}`);
			return;
		}
		record.date = toBulkRegisterDate(record.date, year, month);
		record.spec = record.spec.replace(/['"`]/g, "p");
		records.push(record);
	});
	return { records, errors };
}

// Builds an object keyed by the converted header labels, e.g. { "차순": "1", "B/L NO": "..." }.
function buildBulkRegisterObject(record) {
	return Object.fromEntries(BULK_REGISTER_COLUMNS.map(({ key, label }) => [label, record[key]]));
}

function openBulkRegisterPopup() {
	if (document.querySelector(".bulk-register-overlay")) {
		return;
	}
	const overlay = document.createElement("div");
	overlay.className = "row-edit-overlay bulk-register-overlay";
	overlay.innerHTML = `
		<div class="row-edit-popup bulk-register-popup" role="dialog" aria-modal="true" aria-label="일괄등록">
			<header class="row-edit-header">일괄등록</header>
			<div class="row-edit-body">
				<input type="file" class="bulk-register-input" accept=".xlsx,.xls,.csv" aria-label="일괄등록 파일 선택">
				<div class="bulk-register-status" hidden>
					<p class="bulk-register-status-text">파일 변환중...</p>
					<progress class="bulk-register-progress" max="100" value="0"></progress>
				</div>
			</div>
			<footer class="row-edit-footer">
				<button type="button" class="new-record-cancel">취소</button>
			</footer>
		</div>
	`;
	document.body.append(overlay);
	makePopupDraggable(overlay);

	const input = overlay.querySelector(".bulk-register-input");
	input.focus();

	input.addEventListener("change", async () => {
		const file = input.files[0];
		if (!file) {
			return;
		}
		const statusBox = overlay.querySelector(".bulk-register-status");
		const progress = overlay.querySelector(".bulk-register-progress");
		statusBox.hidden = false;
		input.disabled = true;
		try {
			state.excelUpload = await readUploadedExcelFile(file, (percent) => {
				progress.value = percent;
			});
			state.activeView = "excel-upload";
			overlay.remove();
			renderTable();
		} catch (error) {
			console.error("엑셀 파일 읽기 실패", error);
			statusBox.hidden = true;
			input.disabled = false;
			input.value = "";
		}
	});

	overlay.addEventListener("click", (event) => {
		if (event.target.closest(".new-record-cancel")) {
			overlay.remove();
		}
	});
}

let sheetJsModulePromise = null;

function loadSheetJs() {
	sheetJsModulePromise ??= import("https://cdn.sheetjs.com/xlsx-0.20.3/package/xlsx.mjs");
	return sheetJsModulePromise;
}

async function readUploadedExcelFile(file, onProgress = () => {}) {
	onProgress(10);
	const XLSX = await loadSheetJs();
	onProgress(30);
	const workbook = XLSX.read(await file.arrayBuffer(), { type: "array" });
	onProgress(60);
	const sheetRows = Object.fromEntries(
		workbook.SheetNames.map((name, index) => {
			const rows = tagRowGroups(trimRowsToSequence(XLSX.utils.sheet_to_json(workbook.Sheets[name], { header: 1, defval: "" })));
			onProgress(60 + Math.round(((index + 1) / workbook.SheetNames.length) * 35));
			return [name, rows];
		})
	);
	onProgress(100);
	return { fileName: file.name, sheetNames: workbook.SheetNames, sheetRows, activeSheet: workbook.SheetNames[0] ?? "" };
}

// Each body row gets a group from 컨테이너유형: a new group starts at each non-empty value, and empty (merged) cells stay in the previous group.
// Rows split during verification keep the group through copyRow.
function tagRowGroups(rows) {
	const containerIndex = findBulkHeaderIndex(rows[0] ?? [], "container");
	let group = 0;
	rows.slice(1).forEach((row) => {
		const containerValue = containerIndex >= 0 ? String(row[containerIndex] ?? "").trim() : "";
		if (containerIndex < 0 || containerValue !== "" || group === 0) {
			group += 1;
		}
		row.group = group;
	});
	return rows;
}

function copyRow(row) {
	const copy = [...row];
	copy.group = row.group;
	return copy;
}

// Keeps the header and body rows up to the last row that has a 차순 value. Sheets without a 차순 column are kept as-is.
function trimRowsToSequence(rows) {
	if (!rows.length) {
		return rows;
	}
	const sequenceIndex = rows[0].findIndex((value) => String(value).trim() === "차순");
	if (sequenceIndex < 0) {
		return rows;
	}
	let lastIndex = 0;
	rows.forEach((row, index) => {
		if (index > 0 && String(row[sequenceIndex] ?? "").trim()) {
			lastIndex = index;
		}
	});
	return rows.slice(0, lastIndex + 1);
}

// Verification only applies to rows whose 차순 is 50 or less.
const VERIFY_SEQUENCE_LIMIT = 50;

// 품명 column position (0-based): the 7th column.
const PRODUCT_COLUMN_INDEX = 6;

function isWithinVerifyLimit(row, sequenceIndex) {
	if (sequenceIndex < 0) {
		return true;
	}
	const sequence = Number(String(row[sequenceIndex] ?? "").trim());
	return Number.isNaN(sequence) || sequence <= VERIFY_SEQUENCE_LIMIT;
}

// Fills blank B/L NO cells from the row above. Runs only when the B/L NO header is clicked.
function fillDownRows(rows, kind) {
	if (!rows.length) {
		return rows;
	}
	const [headerRow, ...bodyRows] = rows;
	const fillIndex = findBulkHeaderIndex(headerRow, kind);
	const sequenceIndex = headerRow.findIndex((value) => String(value).trim() === "차순");
	if (fillIndex < 0) {
		return rows;
	}
	const result = [];
	for (const row of bodyRows) {
		const copy = copyRow(row);
		if (sequenceIndex >= 0 && !String(copy[sequenceIndex] ?? "").trim()) {
			result.push(...bodyRows.slice(result.length).map((rest) => copyRow(rest)));
			break;
		}
		if (!isWithinVerifyLimit(copy, sequenceIndex)) {
			result.push(copy);
			continue;
		}
		const previousRow = result[result.length - 1];
		if (!String(copy[fillIndex] ?? "").trim() && previousRow) {
			copy[fillIndex] = previousRow[fillIndex];
		}
		result.push(copy);
	}
	return [headerRow, ...result];
}

function findBulkHeaderIndex(headerRow, kind) {
	if (kind === "bl") {
		return headerRow.findIndex((value) => String(value).replace(/\s/g, "").toUpperCase() === "B/LNO");
	}
	if (kind === "container") {
		return headerRow.findIndex((value) => String(value).replace(/\s/g, "") === "컨테이너유형");
	}
	// 품명 header was renamed to 발부품목 in some files, so the 6th column is used by position.
	return PRODUCT_COLUMN_INDEX;
}

// Splits comma-separated 품명 into one row per item. Runs only when the 품명 header is clicked.
function splitProductRows(rows) {
	if (!rows.length) {
		return rows;
	}
	const [headerRow, ...bodyRows] = rows;
	const productIndex = findBulkHeaderIndex(headerRow, "product");
	const sequenceIndex = headerRow.findIndex((value) => String(value).trim() === "차순");
	const result = [];
	bodyRows.forEach((row) => {
		const copy = copyRow(row);
		if (productIndex < 0 || !isWithinVerifyLimit(copy, sequenceIndex)) {
			result.push(copy);
			return;
		}
		let productText = String(copy[productIndex] ?? "").trim();
		const previousTextPrefix = result
			.slice()
			.reverse()
			.map((previousRow) => String(previousRow[productIndex] ?? "").split(/\d/)[0].trim())
			.find(Boolean);
		if (/^\d/.test(productText) && previousTextPrefix) {
			productText = `${previousTextPrefix} ${productText}`;
			copy[productIndex] = productText;
		}
		// Commas between thousands digits (e.g. "1,000") are kept by the lookarounds below.
		const productNames = productText
			.split(/(?<!\d),|,(?!\d{3}(?!\d))/)
			.map((name) => name.trim())
			.filter(Boolean)
			.map((name, index, names) => {
				const previousText = names
					.slice(0, index)
					.reverse()
					.map((previous) => previous.split(/\d/)[0].trim())
					.find(Boolean) ?? "";
				return /^\d/.test(name) && previousText ? `${previousText} ${name}` : name;
			});
		if (!productNames.length) {
			result.push(copy);
			return;
		}
		productNames.forEach((name) => {
			const piece = [...copy.slice(0, productIndex), name, ...copy.slice(productIndex + 1)];
			piece.group = copy.group;
			result.push(piece);
		});
	});
	// Cuts the last English letter from 품명, pastes it into 컨테이너유형, and stores the number before it in Pallet (P) or Ea (B).
	const containerIndex = findBulkHeaderIndex(headerRow, "container");
	result.forEach((row) => {
		if (productIndex < 0) {
			return;
		}
		const match = String(row[productIndex] ?? "").trim().match(/(\d*)\s*([A-Za-z])$/);
		if (!match) {
			return;
		}
		const [, count, letter] = match;
		const upperLetter = letter.toUpperCase();
		row[productIndex] = String(row[productIndex]).trim().slice(0, -1).trim();
		if (containerIndex >= 0) {
			row[containerIndex] = `${String(row[containerIndex] ?? "").replace(/`/g, "")}${upperLetter}`;
		}
		if (upperLetter === "P") {
			row.extra = { Pallet: count, Ea: "0" };
		} else if (upperLetter === "B") {
			row.extra = { Ea: count, Pallet: "0" };
		}
	});
	// After verification, 품명 keeps only the text before "-", and Container is set to 미정_<group>_코만.
	result.forEach((row) => {
		if (productIndex >= 0) {
			row[productIndex] = String(row[productIndex] ?? "").split("-")[0].trim();
		}
		row.extra = { ...row.extra, Container: `미정_${row.group}_코만` };
	});
	return [headerRow, ...result];
}

function showToast(message, duration = 2500) {
	const toast = document.createElement("div");
	toast.className = "toast-message";
	toast.textContent = message;
	document.body.append(toast);
	setTimeout(() => toast.remove(), duration);
}

function openVerifyPopup() {
	const overlay = document.createElement("div");
	overlay.className = "row-edit-overlay excel-verify-overlay";
	overlay.innerHTML = `
		<div class="row-edit-popup bulk-register-popup" role="dialog" aria-modal="true" aria-label="정규화 검증">
			<header class="row-edit-header">정규화 검증</header>
			<div class="row-edit-body">
				<div class="bulk-register-status">
					<p class="bulk-register-status-text">정규화 검증 중...</p>
					<progress class="bulk-register-progress"></progress>
					<p class="bulk-register-status-text excel-verify-elapsed">경과 시간 0초</p>
				</div>
			</div>
			<footer class="row-edit-footer"></footer>
		</div>
	`;
	document.body.append(overlay);
	return {
		setElapsed(seconds) {
			overlay.querySelector(".excel-verify-elapsed").textContent = `경과 시간 ${seconds}초`;
		},
		showResult({ elapsed, before, added, total }) {
			overlay.querySelector(".row-edit-body").innerHTML = `
				<div class="bulk-register-status">
					<p class="bulk-register-status-text">기존 row count: ${before}</p>
					<p class="bulk-register-status-text">신규 row count: ${added}</p>
					<p class="bulk-register-status-text">total row count: ${total}</p>
					<p class="bulk-register-status-text">경과 시간 ${elapsed}초</p>
				</div>
			`;
			overlay.querySelector(".row-edit-footer").innerHTML = `<button type="button" class="new-record-cancel excel-verify-confirm">확인</button>`;
			overlay.querySelector(".excel-verify-confirm").addEventListener("click", () => overlay.remove());
		},
	};
}

// Maps the selected sheet rows to schedule records: header text -> node key.
function normalizeUploadDate(value) {
	const pad = (number) => String(number).padStart(2, "0");
	const format = (year, month, day) => `${year}-${pad(month)}-${pad(day)}`;
	// Excel stores dates as serial numbers when the cell is not formatted as text.
	if (typeof value === "number") {
		const date = new Date(Date.UTC(1899, 11, 30) + value * 86400000);
		return format(date.getUTCFullYear(), date.getUTCMonth() + 1, date.getUTCDate());
	}
	// Keep only the digits; the last number is the day, and year/month come from today.
	const numbers = String(value ?? "").match(/\d+/g);
	if (!numbers) {
		return UNDECIDED_DATE;
	}
	const today = new Date();
	return format(today.getFullYear(), today.getMonth() + 1, Number(numbers[numbers.length - 1]));
}

// Maps the selected sheet rows to schedule records: header text -> node key.
function buildExcelUploadRecords(rows, selectedIndexes) {
	const headerRow = rows[0] ?? [];
	const headerIndex = (label) => headerRow.findIndex((value) => String(value).replace(/\s/g, "") === label);
	const dateHeaderIndex = headerRow.findIndex((value) => String(value).replace(/\s/g, "").includes("입고요청일"));
	const indexes = {
		count: headerIndex("차순"),
		date: dateHeaderIndex >= 0 ? dateHeaderIndex : headerRow.findIndex((value) => String(value).replace(/\s/g, "").includes("입고")),
		remark: headerIndex("특이사항"),
		spec: findBulkHeaderIndex(headerRow, "container"),
		bl: findBulkHeaderIndex(headerRow, "bl"),
		description: findBulkHeaderIndex(headerRow, "product"),
	};
	const cell = (row, index) => (index >= 0 ? String(row[index] ?? "").trim() : "");
	return selectedIndexes.map((bodyIndex) => {
		const row = rows[bodyIndex + 1];
		return {
			date: normalizeUploadDate(row[indexes.date]),
			count: cell(row, indexes.count),
			spec: cell(row, indexes.spec).replace(/[^A-Za-z0-9]/g, ""),
			bl: cell(row, indexes.bl),
			remark: cell(row, indexes.remark),
			description: cell(row, indexes.description),
			container: row.extra?.Container ?? "",
			incargo: row.extra?.Ea ?? "",
			Pqty: row.extra?.Pallet ?? "",
			consignee: "코만",
		};
	});
}

async function uploadSelectedExcelRows() {
	const upload = state.excelUpload;
	const section = app.querySelector(".app-excel");
	if (!upload || !section) {
		return;
	}
	const selectedIndexes = Array.from(section.querySelectorAll(".excel-row-select:checked")).map((input) =>
		Number(input.closest("tr").dataset.rowIndex)
	);
	if (!selectedIndexes.length) {
		showToast("선택된 row가 없습니다.");
		return;
	}
	const records = buildExcelUploadRecords(upload.sheetRows[upload.activeSheet] ?? [], selectedIndexes);
	if (!window.confirm(`선택된 ${records.length}건을 업로드합니다.\n\n계속하시겠습니까?`)) {
		return;
	}
	if (!confirmOverwriteScheduleRecords(await findExistingScheduleRecords(records))) {
		return;
	}
	try {
		await writeScheduleRecords(records);
	} catch (error) {
		showToast(error.message || "업로드 중 오류가 발생했습니다.");
		return;
	}
	state.scheduleYears = [];
	showToast(`${records.length}건 업로드 완료`);
}

function renderExcelUploadView() {
	const section = app.querySelector(".app-excel");
	const upload = state.excelUpload;
	if (!section || !upload) {
		return;
	}
	const rows = upload.sheetRows[upload.activeSheet] ?? [];
	const width = rows.reduce((max, row) => Math.max(max, row.length), 0);
	const [headerRow = [], ...bodyRows] = rows;
	const blHeaderIndex = findBulkHeaderIndex(headerRow, "bl");
	const productHeaderIndex = findBulkHeaderIndex(headerRow, "product");
	const containerHeaderIndex = findBulkHeaderIndex(headerRow, "container");
	const EXCEL_EXTRA_COLUMNS = ["Container", "Ea", "Pallet"];
	// Two alternating blue shades by group.
	const EXCEL_GROUP_SHADES = 2;
	const headHtml = Array.from({ length: width }, (_, index) => {
		const kind = index === blHeaderIndex ? "bl" : index === containerHeaderIndex ? "container" : index === productHeaderIndex ? "product" : "";
		const attributes = kind ? ` class="excel-validate-header" data-validate="${kind}" title="verification"` : "";
		return `<th${attributes}>${escapeHtml(String(headerRow[index] ?? ""))}</th>`;
	}).join("");
	// Only the first 50 body rows are rendered; scrolling past them shows a toast instead of loading more.
	const EXCEL_ROW_LIMIT = 50;
	const EXCEL_CONTAINER_SHEET_NAME = "화인";
	const totalColumns = width + EXCEL_EXTRA_COLUMNS.length + 1;
	const rowHtml = (row, index) => `<tr data-row-index="${index}" class="excel-group-${(row.group ?? 0) % EXCEL_GROUP_SHADES}"><td class="select-cell"><input type="checkbox" class="excel-row-select"></td>${Array.from({ length: width }, (_, index) => `<td>${escapeHtml(String(row[index] ?? "").replace(index === containerHeaderIndex ? /[^A-Za-z0-9]/g : /$^/g, ""))}</td>`).join("")}${EXCEL_EXTRA_COLUMNS.map((label) => `<td>${escapeHtml(String(row.extra?.[label] ?? ""))}</td>`).join("")}</tr>`;
	const initialBodyHtml = bodyRows.length
		? bodyRows.slice(0, EXCEL_ROW_LIMIT).map(rowHtml).join("")
		: `<tr><td class="empty" colspan="${totalColumns}">데이터가 없습니다.</td></tr>`;
	const sheetTabsHtml = upload.sheetNames
		.map((name) => `<button class="sheet-tab ${name === upload.activeSheet ? "active" : ""}" type="button" data-excel-sheet="${escapeHtml(name)}">${name === EXCEL_CONTAINER_SHEET_NAME ? "verification" : escapeHtml(name)}</button>`)
		.join("");
	const columnWeights = [5, 1, 5, 1, 3, 5, 5];
	const productNameIndex = Math.max(0, headerRow.findIndex((value) => String(value).trim() === "품명"));
	const requestDateIndex = headerRow.findIndex((value) => String(value).trim() === "입고요청일");
	const weightOf = (index) => (columnWeights[index] ?? 1) * (index === productNameIndex ? 1.5 : 1) * (index === requestDateIndex ? 0.5 : 1);
	const extraWeightOf = (label) => (label === "Ea" || label === "Pallet" ? 1.5 : 3);
	const widthWeights = [1, ...Array.from({ length: width }, (_, index) => weightOf(index)), ...EXCEL_EXTRA_COLUMNS.map((label) => extraWeightOf(label))];
	const totalWeight = widthWeights.reduce((sum, weight) => sum + weight, 0);
	const colgroupHtml = widthWeights.map((weight) => `<col style="width:${(weight / totalWeight) * 100}%">`).join("");
	section.innerHTML = `
		<section class="table-section">
			<div class="sheet-tabs">${sheetTabsHtml}<button class="sheet-tab sheet-upload-tab" type="button" title="파일 업로드">Upload</button></div>
			<div class="table-wrap">
				<table style="table-layout:fixed;width:100%;">
					<colgroup>${colgroupHtml}</colgroup>
					<thead><tr><th class="select-cell"></th>${headHtml}${EXCEL_EXTRA_COLUMNS.map((label) => `<th>${label}</th>`).join("")}</tr></thead>
					<tbody>${initialBodyHtml}</tbody>
				</table>
			</div>
		</section>
	`;
	const tableWrap = section.querySelector(".table-wrap");
	let limitToastShown = false;
	tableWrap.addEventListener("scroll", () => {
		if (bodyRows.length <= EXCEL_ROW_LIMIT || limitToastShown) {
			return;
		}
		if (tableWrap.scrollTop + tableWrap.clientHeight >= tableWrap.scrollHeight - 20) {
			limitToastShown = true;
			showToast(`${EXCEL_ROW_LIMIT}행까지만 표시됩니다. (전체 ${bodyRows.length}행)`);
		}
	});
	section.querySelector(".sheet-upload-tab").addEventListener("click", uploadSelectedExcelRows);
	// Holding a row checkbox for 2 seconds checks that row and every row after it.
	const EXCEL_LONG_PRESS_MS = 2000;
	let longPressTimer = null;
	let longPressFired = false;
	tableWrap.addEventListener("pointerdown", (event) => {
		const checkbox = event.target.closest(".excel-row-select");
		if (!checkbox) {
			return;
		}
		longPressFired = false;
		clearTimeout(longPressTimer);
		longPressTimer = setTimeout(() => {
			longPressFired = true;
			const rowsFromHere = Array.from(checkbox.closest("tr").parentElement.children);
			rowsFromHere.slice(rowsFromHere.indexOf(checkbox.closest("tr"))).forEach((row) => {
				const input = row.querySelector(".excel-row-select");
				if (input) {
					input.checked = true;
				}
			});
		}, EXCEL_LONG_PRESS_MS);
	});
	["pointerup", "pointerleave", "pointercancel"].forEach((type) =>
		tableWrap.addEventListener(type, () => clearTimeout(longPressTimer))
	);
	tableWrap.addEventListener("click", (event) => {
		if (event.target.closest(".excel-row-select") && longPressFired) {
			event.preventDefault();
			longPressFired = false;
		}
	});
	section.querySelectorAll("[data-excel-sheet]").forEach((button) => {
		button.addEventListener("click", () => {
			upload.activeSheet = button.dataset.excelSheet;
			const sheetName = upload.activeSheet;
			upload.validated ??= {};
			if (sheetName !== EXCEL_CONTAINER_SHEET_NAME) {
				renderExcelUploadView();
				return;
			}
			const rowsBefore = (upload.sheetRows[sheetName] ?? []).length - 1;
			const verifyPopup = openVerifyPopup();
			const startedAt = performance.now();
			const elapsedSeconds = () => Math.floor((performance.now() - startedAt) / 1000);
			const timer = setInterval(() => verifyPopup.setElapsed(elapsedSeconds()), 1000);
			// Deferred so the popup paints before the work runs.
			setTimeout(() => {
				["bl", "container", "product"].forEach((kind) => {
					const key = `${sheetName}:${kind}`;
					if (!upload.validated[key]) {
						const sheetRows = upload.sheetRows[sheetName] ?? [];
						upload.sheetRows[sheetName] = kind === "product" ? splitProductRows(sheetRows) : fillDownRows(sheetRows, kind);
						upload.validated[key] = true;
					}
				});
				clearInterval(timer);
				const rowsAfter = (upload.sheetRows[sheetName] ?? []).length - 1;
				renderExcelUploadView();
				verifyPopup.showResult({
					elapsed: elapsedSeconds(),
					before: rowsBefore,
					added: rowsAfter - rowsBefore,
					total: rowsAfter,
				});
			}, 0);
		});
	});
	// Each validation runs once per sheet, when its header is clicked.
	upload.validated ??= {};
	section.querySelectorAll("[data-validate]").forEach((header) => {
		header.addEventListener("click", () => {
			const kind = header.dataset.validate;
			const key = `${upload.activeSheet}:${kind}`;
			if (upload.validated[key]) {
				return;
			}
			const sheetRows = upload.sheetRows[upload.activeSheet] ?? [];
			upload.sheetRows[upload.activeSheet] = kind === "product" ? splitProductRows(sheetRows) : fillDownRows(sheetRows, kind);
			upload.validated[key] = true;
			renderExcelUploadView();
		});
	});
}

function buildStockDetailSectionHtml(row) {
	const rowsHtml = STOCK_DETAIL_KEYS.map((key) => {
		const headerIndex = headers.findIndex((header) => header.replace("/", "_") === key);
		const value = headerIndex >= 0 ? String(row[headerIndex] ?? "") : "";
		return `<tr><th>${escapeHtml(key)}</th><td><input type="text" class="stock-detail-input" data-key="${escapeHtml(key)}" value="${escapeHtml(value)}"></td></tr>`;
	}).join("");
	return `<h3 class="release-title stock-detail-header"><span>세부등록</span><button type="button" class="stock-detail-submit">Submit</button></h3><table class="stock-detail-table"><thead><tr><th>key</th><th>value</th></tr></thead><tbody>${rowsHtml}</tbody></table>`;
}

async function submitStockDetail(section) {
	const value = {};
	section.querySelectorAll(".stock-detail-input").forEach((input) => {
		value[input.dataset.key] = input.value.trim();
	});
	const consignee = String(state.activeSheetName ?? "").trim();
	if (!consignee || /[.#$[\]/]/.test(consignee)) {
		window.alert("화주명을 확인해 주세요. (. # $ [ ] / 사용 불가)");
		return;
	}
	const key = [value["반입일"], value["BL"], value["품목"]].map((part) => String(part ?? "").trim()).filter(Boolean).join("_");
	if (!key || /[.#$[\]/\r\n]/.test(key)) {
		window.alert("반입일, BL, 품목으로 키를 만들 수 없습니다. (. # $ [ ] / 사용 불가)");
		return;
	}
	const path = `${FIREBASE_DB_ROOT_PATH}/${consignee}/${key}`;
	const snapshot = await get(ref(state.database, path));
	const warning = snapshot.exists() ? `\n\n※ 이미 존재하여 덮어쓰는 키입니다:\n${key}` : "";
	if (!window.confirm(`아래 내용을 서버에 저장하시겠습니까?\n\n- ${path}\n  ${JSON.stringify(value)}${warning}`)) {
		return;
	}
	try {
		await set(ref(state.database, path), value);
		window.alert("저장되었습니다.");
	} catch (error) {
		window.alert(error.message || "저장 중 오류가 발생했습니다.");
	}
}

// Loads the consignee keys of BaseRef/consigneeRef for the new-record consignee select.
async function loadConsigneeRefKeys() {
	const snapshot = await get(ref(state.database, "DeptName/WareHouseDept2/BaseRef/consigneeRef"));
	return Object.keys(snapshot.val() ?? {}).sort((a, b) => a.localeCompare(b, "ko"));
}

// Description options of the selected consignee: the keys under BaseRef/consigneeRef/{consignee}.
const consigneeDescriptionCache = new Map();

async function refreshNewRecordDescriptions(overlay) {
	const consignee = overlay.querySelector('[data-key="consignee"]')?.value.trim() ?? "";
	const isNewRecord = overlay.classList.contains("new-record-overlay");
	if (isNewRecord && consignee && !/[.#$[\]/]/.test(consignee) && !consigneeDescriptionCache.has(consignee)) {
		const snapshot = await get(ref(state.database, `DeptName/WareHouseDept2/BaseRef/consigneeRef/${consignee}`));
		consigneeDescriptionCache.set(consignee, Object.keys(snapshot.val() ?? {}).sort((a, b) => a.localeCompare(b, "ko")));
	}
	refreshDescriptionOptions(overlay);
}

// Reads { layout, grocery } stored under BaseRef/consigneeRef/{consignee}/{description}.
async function loadDescriptionRef(consignee, description) {
	if (!consignee || !description || /[.#$[\]/]/.test(consignee + description)) {
		return null;
	}
	const snapshot = await get(ref(state.database, `DeptName/WareHouseDept2/BaseRef/consigneeRef/${consignee}/${description}`));
	return snapshot.val();
}

async function applyDescriptionRefToNewRecord(overlay) {
	const description = overlay.querySelector('[data-key="description"]')?.value.trim() ?? "";
	const consignee = overlay.querySelector('[data-key="consignee"]')?.value.trim() ?? "";
	const value = await loadDescriptionRef(consignee, description);
	const layoutInput = overlay.querySelector('[data-key="layout"]');
	if (layoutInput) {
		const layout = value?.layout ?? "";
		layoutInput.value = layout;
	}
	const grocery = String(value?.grocery ?? "").toUpperCase();
	const unitRadio = overlay.querySelector(`input[name="incargo-unit"][value="${grocery}"]`);
	if (unitRadio) {
		unitRadio.checked = true;
	}
}

async function applyDescriptionRefToItemRow(row, consignee) {
	const descriptionSelect = row.querySelector('[data-item="description"]');
	const description = descriptionSelect.value.trim();
	const value = await loadDescriptionRef(consignee, description);
	if (descriptionSelect.value.trim() !== description) {
		return;
	}
	row.querySelector("th").textContent = value?.layout || "Layout";
	const grocery = String(value?.grocery ?? "").toUpperCase();
	if (grocery === "G" || grocery === "N") {
		row.querySelector('[data-item="unit"]').value = grocery;
	}
}

function openNewRecordPopup(prefill = {}) {
	const fieldHeaders = Array.from(app.querySelectorAll(".schedule-table thead th[data-key]"));
	if (!fieldHeaders.length || document.querySelector(".new-record-overlay")) {
		return;
	}
	const today = getTodayDateString();
	const fieldsHtml = buildFieldsWithQuantityHtml((key) => (key === "date" ? today : (prefill[key] ?? "")), { descriptionPicker: true });

	const overlay = document.createElement("div");
	overlay.className = "row-edit-overlay new-record-overlay";
	overlay.innerHTML = `
		<div class="row-edit-popup new-record-popup" role="dialog" aria-modal="true" aria-label="신규자료">
			<header class="row-edit-header">신규자료<span class="new-record-message"></span></header>
			<div class="row-edit-body">
				${fieldsHtml}
			</div>
			<footer class="row-edit-footer">
				<div class="new-record-add-group">
					<button type="button" class="des-group-toggle">품목추가</button>
				</div>
				<div class="new-record-action-group">
					<button type="button" class="new-record-cancel">취소</button>
					<button type="button" class="row-edit-save new-record-save">저장</button>
				</div>
			</footer>
		</div>
	`;
	document.body.append(overlay);
	bindScheduleFieldEvents(overlay);
	applyNewRecordPrefill(overlay, prefill);
	loadConsigneeRefKeys()
		.then((keys) => {
			const consigneeSelect = overlay.querySelector('select[data-key="consignee"]');
			if (!consigneeSelect) {
				return;
			}
			const current = consigneeSelect.value;
			const options = current && !keys.includes(current) ? [...keys, current] : keys;
			consigneeSelect.innerHTML = buildSelectOptionsHtml(options, current);
			refreshNewRecordDescriptions(overlay).catch((error) => console.error("품명 목록 로드 실패", error));
		})
		.catch((error) => console.error("화주 목록 로드 실패", error));
	makePopupDraggable(overlay);

	const messageEl = overlay.querySelector(".new-record-message");
	const collectForm = () => collectFormValues(overlay);
	const showMessage = (text) => {
		messageEl.textContent = text;
	};
	const saveRecords = async () => {
		const cargoContainers = overlay.cargoContainers ?? [];
		const itemRecords = collectItemTableRecords(overlay);
		const useCargoContainers = !itemRecords.length && cargoContainers.length > 1;
		const formRecord = collectForm();
		const hasFormEntry = ["description", "Pqty", "incargo"].some((key) => String(formRecord[key] ?? "").trim());
		const rawRecords = itemRecords.length
			? [...(hasFormEntry ? [formRecord] : []), ...itemRecords]
			: useCargoContainers
				? cargoContainers.map((container) => ({
					...collectForm(),
					container: container.containerNo,
					count: container.sealNo
				}))
				: [collectForm()];
		const records = rawRecords.map(applyUndefinedFallback);
		const emptyLabels = new Set();
		records.forEach((record) => {
			fieldHeaders
				.filter((th) => !OPTIONAL_NEW_RECORD_KEYS.has(th.dataset.key))
				.forEach((th) => {
					if (th.dataset.key === "spec") {
						getEmptySpecGroupLabels(record.spec).forEach((label) => emptyLabels.add(label));
					} else if (!String(record[th.dataset.key] ?? "").trim()) {
						emptyLabels.add(th.textContent.trim());
					}
				});
		});
		if (emptyLabels.size) {
			window.alert(`공란이 있어 저장을 보류합니다.\n\n공란 항목: ${[...emptyLabels].join(", ")}\n\n내용을 입력한 후 다시 저장해 주세요.`);
			return;
		}
		const error = records.map(getScheduleRecordError).find(Boolean);
		if (error) {
			showMessage(error);
			return;
		}
		if (useCargoContainers) {
			const list = cargoContainers
				.map((container, index) => `${index + 1}. ${container.containerNo} / 봉인번호 ${container.sealNo || "-"} / ${container.containerSpec || "-"}`)
				.join("\n");
			if (!window.confirm(`총 ${cargoContainers.length}개 컨테이너를 저장합니다.\n\n${list}\n\n저장하시겠습니까?`)) {
				return;
			}
		} else {
			const list = records
				.map((record, index) => `${index + 1}. ${record.date} / ${record.consignee} / ${record.container} / ${record.bl} / ${record.description} / Plt ${record.Pqty || "-"} / Ea ${record.incargo || "-"}`)
				.join("\n");
			if (!window.confirm(`총 ${records.length}건을 저장합니다.\n\n${list}\n\n저장하시겠습니까?`)) {
				return;
			}
		}

		const saveButton = overlay.querySelector(".new-record-save");
		saveButton.disabled = true;
		try {
			if (itemRecords.length && !confirmOverwriteScheduleRecords(await findExistingScheduleRecords(records))) {
				saveButton.disabled = false;
				return;
			}
			await writeScheduleRecords(records, (index) => showMessage(`저장 중 ${index + 1}/${records.length}`));
			for (const record of records) {
				await registerConsigneeDescriptionRef(record);
			}
		} catch (error) {
			saveButton.disabled = false;
			showMessage(error.message || "저장 중 오류가 발생했습니다.");
			return;
		}

		overlay.remove();
		document.querySelector(".item-table-overlay")?.remove();
		state.scheduleYears = [];
		if (/^\d{4}-/.test(records[0].date)) {
			state.scheduleYear = records[0].date.slice(0, 4);
		}
		await loadScheduleView({ refresh: true });
	};

	overlay.addEventListener("click", (event) => {
		if (event.target.closest(".new-record-cancel")) {
			overlay.remove();
		} else if (event.target.closest(".new-record-save")) {
			saveRecords();
		}
	});
}


async function loadSheetNamesFromDatabase() {
	if (!state.database) {
		throw new Error("Firebase Database 초기화 실패");
	}

	const response = await fetchDatabaseRest(FIREBASE_DB_ROOT_PATH);
	if (!response.ok) {
		throw new Error("시트 목록 조회에 실패했습니다.");
	}

	const rootKeys = await response.json();
	if (!rootKeys || typeof rootKeys !== "object") {
		throw new Error("Realtime Database 시트 목록 형식이 올바르지 않습니다.");
	}

	const sheetNames = Object.keys(rootKeys).filter((key) => key !== "_meta");
	if (!sheetNames.length) {
		throw new Error("시트 노드가 없습니다. wms/consignee 하위 데이터를 확인하세요.");
	}

	state.sheetNames = sheetNames;
}

async function loadSheetRowsFromDatabase(sheetName, forceReload = false) {
	if (!state.database || !sheetName) {
		return;
	}

	if (!forceReload && Array.isArray(state.sheetRowsByName[sheetName])) {
		return;
	}

	const sheetSnapshot = await get(ref(state.database, `${FIREBASE_DB_ROOT_PATH}/${sheetName}`));
	if (!sheetSnapshot.exists()) {
		state.sheetRowsByName[sheetName] = [];
		return;
	}

	state.sheetRowsByName[sheetName] = parseRowsFromSheetNode(sheetSnapshot.val());
}

const LAST_UPLOAD_REPO_API = "https://api.github.com/repos/koacaiia/WmsIni/commits/main";
let lastUploadTimePromise = null;

// Reads the latest commit time from GitHub; the browser cannot read local git history.
function loadLastUploadTime(element) {
	if (!element) {
		return;
	}
	lastUploadTimePromise ??= fetch(LAST_UPLOAD_REPO_API, { headers: { Accept: "application/vnd.github+json" } })
		.then((response) => (response.ok ? response.json() : Promise.reject(new Error(String(response.status)))))
		.then((data) => {
			const date = new Date(data.commit.committer.date);
			const pad = (number) => String(number).padStart(2, "0");
			return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())} ${pad(date.getHours())}:${pad(date.getMinutes())}:${pad(date.getSeconds())}`;
		})
		.catch(() => {
			lastUploadTimePromise = null;
			return "확인 불가";
		});
	lastUploadTimePromise.then((text) => {
		element.textContent = `최종 업로드: ${text}`;
	});
}

function renderTable() {
	if (!app) {
		return;
	}

	const rows = extractSheetRows(state.activeSheetName);
	const visibleColumnIndexes = getVisibleColumnIndexes();
	const visibleHeaders = visibleColumnIndexes.map((index) => headers[index]);
	const blColumnIndex = headers.indexOf("BL");
	const blGroupColors = new Map();
	let nextBlGroupIndex = 0;
	const headHtml = `<th class="select-header">출고</th><th class="register-header">등록</th>` + visibleHeaders
		.map(
			(label) =>
				`<th class="toggle-header" title="클릭하여 ${state.showAllColumns ? "핵심 컬럼만" : "전체 컬럼"} 보기">${label}</th>`
		)
		.join("");
	const bodyHtml = rows.length
		? rows
				.map((row, rowIndex) => {
					const currentBlValue = blColumnIndex >= 0 ? String(row[blColumnIndex] ?? "").trim() : "";
					const groupKey = currentBlValue || "__EMPTY__";
					const rowBackgroundColor = groupKey === "__EMPTY__"
						? "#ffffff"
						: (() => {
								if (!blGroupColors.has(groupKey)) {
									blGroupColors.set(groupKey, nextBlGroupIndex % 2 === 0 ? "#e9edf2" : "#ffffff");
									nextBlGroupIndex += 1;
								}
								return blGroupColors.get(groupKey);
							})();
					const rowStyle = ` style="background-color:${rowBackgroundColor};"`;
					return `<tr data-row-index="${rowIndex}"${rowStyle}><td class="select-cell"><input type="radio" aria-label="출고 선택"${state.selectedRowIndices.has(rowIndex) ? " checked" : ""}></td><td class="register-cell"><input type="radio" class="register-radio" name="register-row" aria-label="등록 선택"${state.registerRowIndex === rowIndex ? " checked" : ""}></td>${visibleColumnIndexes
						.map((index) => {
							const value = row[index] ?? "";
							const isRemark = headers[index] === "비고";
							const isSelectedCell = rowIndex === state.selectedCell?.rowIndex && index === state.selectedCell?.colIndex;
							const classNames = [isRemark ? "remark-cell" : "", isSelectedCell ? "cell-inverted" : ""].filter(Boolean);
							const className = classNames.length ? ` class="${classNames.join(" ")}"` : "";
							const title = isRemark && value ? ` title="${value.replace(/"/g, "&quot;")}"` : "";
							return `<td data-col-index="${index}"${className}${title}${rowStyle}>${value}</td>`;
						})
						.join("")}</tr>`;
				})
				.join("")
		: `<tr><td class="empty" colspan="${visibleHeaders.length + 2}">${escapeHtml(state.sheetLoadError || "데이터가 없습니다.")}</td></tr>`;

	const tabs = state.sheetNames
		.map(
			(name) =>
				`<button class="sheet-tab ${name === state.activeSheetName ? "active" : ""}" data-sheet="${name}">${name}</button>`
		)
		.join("") + `<button class="sheet-tab sheet-add-tab" type="button" title="업체 추가(+)">업체추가(+)</button>`;
	const viewTabsHtml = VIEW_TABS
		.map(
			(view) =>
				`<button class="sheet-tab ${view.id === state.activeView ? "active" : ""}" type="button" data-view="${view.id}">${view.label}</button>`
		)
		.join("");
	const activeReportTab = state.reportTabs.find((tab) => state.activeView === `report:${tab.id}`);
	const reportHash = encodeURIComponent(JSON.stringify(activeReportTab?.records ?? []));
	const ownerName = String(activeReportTab?.records?.[0]?.consignee ?? "").trim();
	const contentHtml = state.activeView === "stock"
		? ""
		: state.activeView === "purchase-order"
			? `<div class="app-purchase-wrap" style="display:flex;gap:12px;align-items:stretch;flex:1 1 auto;min-height:0;"><section class="app-purchase-order" style="flex:3 1 0;min-width:0;"><iframe class="purchase-order-frame" src="./purchase-order.html" title="구매발주서" style="width:100%;height:100%;border:none;background:#fff;"></iframe></section><section class="app-purchase-summary" style="flex:2 1 0;min-width:0;"></section></div>`
		: state.activeView.startsWith("report:")
			? `<section class="app-report" style="flex:1 1 auto;min-height:0;display:flex;flex-direction:column;"><div class="report-toolbar" style="display:flex;justify-content:flex-end;padding:4px 0;"><button type="button" class="report-save-btn">파일저장</button><button type="button" class="report-owner-stock-btn">${escapeHtml(ownerName)}-재고등록</button></div><iframe class="report-frame" src="./report.html#${reportHash}" title="report" style="flex:1 1 auto;width:100%;min-height:0;border:none;background:#fff;"></iframe></section>`
		: state.activeView === "summary"
			? `<section class="app-summary"></section>`
			: state.activeView === "excel-upload"
				? `<section class="app-excel"></section>`
				: `<section class="app-schedule"></section>`;
	const summaryTabHtml = state.summaryTabOpen
		? `<button class="sheet-tab ${state.activeView === "summary" ? "active" : ""}" type="button" data-view="summary">${SUMMARY_TAB_LABEL}</button>`
		: "";
	const reportTabHtml = state.reportTabs
		.map((tab) => `<span class="report-tab-wrap"><button class="sheet-tab ${state.activeView === `report:${tab.id}` ? "active" : ""}" type="button" data-view="report:${escapeHtml(tab.id)}">${escapeHtml(tab.label)}</button><button class="report-tab-close" type="button" data-report-id="${escapeHtml(tab.id)}" aria-label="탭 닫기">×</button></span>`)
		.join("");
	const uploadTabHtml = state.excelUpload
		? `<button class="sheet-tab ${state.activeView === "excel-upload" ? "active" : ""}" type="button" data-view="excel-upload" title="${escapeHtml(state.excelUpload.fileName)}">${escapeHtml(state.excelUpload.fileName)}</button>`
		: "";
	const excelTabHtml = state.activeView === "schedule"
		? `<button class="sheet-tab" id="excel-export-tab" type="button" title="현재 스케줄 표를 Excel 파일로 내보내기">Excel File 생성</button>`
		: "";
	const yearPickerLabelHtml = state.activeView === "schedule"
		? `<label class="year-picker">년도 <select class="year-select" aria-label="년도 선택">${buildYearOptionsHtml()}</select></label>`
		: "";
	const yearButtonsHtml = state.activeView === "schedule"
		? `<button type="button" class="sheet-tab" id="new-record-btn">신규자료+</button><button type="button" class="sheet-tab" id="bulk-register-btn">일괄등록</button><button type="button" class="sheet-tab" id="list-mode-btn" data-mode="edit">목록수정</button><button type="button" class="sheet-tab" id="list-mode-btn" data-mode="delete">목록삭제</button><button type="button" class="sheet-tab" id="summary-open-btn">입고요약</button><button type="button" class="sheet-tab" id="list-mode-btn" data-mode="report">report(재고등록)</button>`
		: "";
	app.innerHTML = `
		<div class="view-tabs">
			<div class="view-tabs-main">${viewTabsHtml}${summaryTabHtml}${reportTabHtml}${uploadTabHtml}${excelTabHtml}<span class="last-upload-time">최종 업로드: 확인 중</span>${yearPickerLabelHtml}</div>
			<div class="view-tabs-actions">${yearButtonsHtml}</div>
		</div>
		${contentHtml}
	`;
	loadLastUploadTime(app.querySelector(".last-upload-time"));

	if (state.activeView === "stock") {
		const stockFragment = document.getElementById("stock-view-template").content.cloneNode(true);
		stockFragment.querySelector(".sheet-tabs").innerHTML = tabs;
		stockFragment.querySelector(".stock-head-row").innerHTML = headHtml;
		stockFragment.querySelector(".stock-body").innerHTML = bodyHtml;
		stockFragment.querySelector(".order-section").innerHTML = buildOrderSectionHtml(rows);
		stockFragment.querySelector(".order-section").addEventListener("click", (event) => {
			if (event.target.closest(".stock-detail-submit")) {
				submitStockDetail(event.currentTarget);
			}
		});
		stockFragment.querySelector(".order-section").addEventListener("input", (event) => {
			const input = event.target.closest(".order-request-input");
			if (!input) {
				return;
			}
			const rowIndex = Number(input.dataset.rowIndex);
			const field = input.dataset.field;
			state.orderRequests[rowIndex] = { ...state.orderRequests[rowIndex], [field]: input.value };
		});
		app.appendChild(stockFragment);
	}

	if (state.activeView === "schedule") {
		loadScheduleView();
		app.querySelector("#new-record-btn")?.addEventListener("click", openNewRecordPopup);
		app.querySelector("#bulk-register-btn")?.addEventListener("click", openBulkRegisterPopup);
		app.querySelector("#excel-export-tab")?.addEventListener("click", exportScheduleTableToExcel);
		app.querySelectorAll("#list-mode-btn").forEach((button) => {
			button.addEventListener("click", () => setListMode(button.dataset.mode));
		});
		updateListModeControls();
	}

	app.querySelector("#summary-open-btn")?.addEventListener("click", openSummaryTab);
	app.querySelector(".report-save-btn")?.addEventListener("click", () => {
		const doc = app.querySelector(".report-frame")?.contentDocument;
		if (doc) {
			saveReportAsExcel(doc);
		}
	});
	app.querySelector(".report-owner-stock-btn")?.addEventListener("click", () => registerStockFromReport(activeReportTab?.records ?? []));
	app.querySelectorAll(".report-tab-close").forEach((button) => {
		button.addEventListener("click", () => closeReportTab(button.dataset.reportId));
	});
	if (state.activeView === "summary") {
		loadSummaryView();
	}
	if (state.activeView === "excel-upload") {
		renderExcelUploadView();
	}

	Array.from(app.querySelectorAll(".sheet-tab[data-view]")).forEach((button) => {
		button.addEventListener("click", () => {
			state.activeView = button.dataset.view;
			renderTable();
		});
	});

	app.querySelector(".year-select")?.addEventListener("change", (event) => {
		state.scheduleYear = event.target.value;
		state.scheduleSelection = new Map();
		loadScheduleView();
	});

	Array.from(app.querySelectorAll(".sheet-tab[data-sheet]")).forEach((button) => {
		button.addEventListener("click", async () => {
			state.selectedRowIndices = new Set();
			state.orderRequests = {};
			state.selectedCell = null;
			state.activeSheetName = button.dataset.sheet || "";
			await loadSheetRowsFromDatabase(state.activeSheetName, true);
			renderTable();
		});
	});

	Array.from(app.querySelectorAll(".sheet-add-tab")).forEach((button) => {
		button.addEventListener("click", () => {
			const inputName = window.prompt("추가할 업체명을 입력하세요.");
			const sheetName = String(inputName ?? "").trim();
			if (!sheetName) {
				return;
			}

			if (!state.sheetNames.includes(sheetName)) {
				state.sheetNames = [...state.sheetNames, sheetName];
			}
			state.sheetRowsByName[sheetName] = state.sheetRowsByName[sheetName] ?? [];
			state.activeSheetName = sheetName;
			state.selectedRowIndices = new Set();
			state.orderRequests = {};
			state.selectedCell = null;
			renderTable();
		});
	});

	Array.from(app.querySelectorAll("th.toggle-header")).forEach((headerCell) => {
		headerCell.addEventListener("click", () => {
			state.showAllColumns = !state.showAllColumns;
			renderTable();
		});
	});

	app.querySelector("tbody")?.addEventListener("click", (event) => {
		const registerRadio = event.target.closest("td.register-cell input[type=\"radio\"]");
		if (registerRadio) {
			const rowIndex = Number(registerRadio.closest("tr").dataset.rowIndex);
			state.registerRowIndex = rowIndex;
			app.querySelectorAll("tbody td.register-cell input[type=\"radio\"]").forEach((radio) => {
				radio.checked = Number(radio.closest("tr").dataset.rowIndex) === rowIndex;
			});
			state.orderView = "detail";
			refreshOrderSection();
			return;
		}

		const selectCell = event.target.closest("td.select-cell");
		const radio = selectCell?.querySelector('input[type="radio"]');
		if (radio) {
			const rowIndex = Number(selectCell.parentElement.dataset.rowIndex);
			const selected = !state.selectedRowIndices.has(rowIndex);
			state.orderView = "release";
			radio.checked = selected;
			if (selected) {
				state.selectedRowIndices.add(rowIndex);
			} else {
				state.selectedRowIndices.delete(rowIndex);
				if (state.selectedCell?.rowIndex === rowIndex) {
					setSelectedCell();
				}
			}
			refreshOrderSection();
			return;
		}

		const cell = event.target.closest("td[data-col-index]");
		if (!cell) {
			return;
		}
		const rowIndex = Number(cell.parentElement.dataset.rowIndex);
		if (!state.selectedRowIndices.has(rowIndex)) {
			return;
		}
		const colIndex = Number(cell.dataset.colIndex);
		setSelectedCell(rowIndex, colIndex);
		openRowEditPopup(rowIndex, colIndex);
	});
}

function setSelectedCell(rowIndex = null, colIndex = null) {
	state.selectedCell = rowIndex === null ? null : { rowIndex, colIndex };
	app.querySelectorAll("td.cell-inverted").forEach((cell) => cell.classList.remove("cell-inverted"));
	if (rowIndex === null) {
		return;
	}
	const cell = app.querySelector(`tbody tr[data-row-index="${rowIndex}"] td[data-col-index="${colIndex}"]`);
	cell?.classList.add("cell-inverted");
}

function buildOrderSectionHtml(rows) {
	if (state.orderView === "detail" && rows[state.registerRowIndex]) {
		return buildStockDetailSectionHtml(rows[state.registerRowIndex]);
	}
	const orderColumns = [
		{ label: "order#", seq: true },
		{ label: "관리번호", source: "BL" },
		{ label: "품명", source: "품목" },
		{ label: "EA", source: "총재고수량(EA)", field: "EA" },
		{ label: "PALLET", source: "총재고수량(PLT)", field: "PLT" },
		{ label: "REMARK", source: "비고", field: "REMARK", type: "text" }
	];
	const selectedIndexes = [...state.selectedRowIndices].filter((rowIndex) => rows[rowIndex]).sort((a, b) => a - b);
	const headHtml = orderColumns.map((column) => `<th>${escapeHtml(column.label)}</th>`).join("");
	const bodyHtml = selectedIndexes
		.map((rowIndex) => {
			const cellsHtml = orderColumns
				.map((column) => {
					if (column.seq) {
						return `<td>${selectedIndexes.indexOf(rowIndex) + 1}</td>`;
					}
					const sourceValue = String(rows[rowIndex][headers.indexOf(column.source)] ?? "");
					if (!column.field) {
						return `<td>${escapeHtml(sourceValue)}</td>`;
					}
					const numberMatch = sourceValue.replace(/,/g, "").match(/-?\d+(\.\d+)?/);
					const value = state.orderRequests[rowIndex]?.[column.field] ?? (column.type === "text" ? sourceValue : numberMatch ? numberMatch[0] : "");
					const inputAttrs = column.type === "text" ? `type="text"` : `type="number" min="0"`;
					return `<td><input ${inputAttrs} class="order-request-input" data-row-index="${rowIndex}" data-field="${column.field}" value="${escapeHtml(value)}"></td>`;
				})
				.join("");
			return `<tr>${cellsHtml}</tr>`;
		})
		.join("");
	const formFields = [
		["차량번호", ""], ["차량종류", ""], ["총 출고수량", ""], ["운송기사", ""],
		["도착지", ""], ["화주명", ""], ["출고일자", ""], ["출고담당자", ""]
	];
	const formHtml = `<div class="release-form">${formFields
		.map(([label]) => `<label><span>${escapeHtml(label)}</span><input type="text" value=""></label>`)
		.join("")}</div>`;
	return `<h3 class="release-title">일반출고리스트</h3>${formHtml}<table class="order-table"><thead><tr>${headHtml}</tr></thead><tbody>${bodyHtml}</tbody></table>`;
}

function refreshOrderSection() {
	const orderSection = app.querySelector(".order-section");
	if (!orderSection) {
		return;
	}
	orderSection.innerHTML = buildOrderSectionHtml(extractSheetRows(state.activeSheetName));
}

function buildYearOptionsHtml() {
	if (!state.scheduleYears.length) {
		return `<option value="">년도 없음</option>`;
	}
	return state.scheduleYears
		.map((year) => `<option value="${year}"${year === state.scheduleYear ? " selected" : ""}>${year}</option>`)
		.join("");
}

async function loadScheduleYears() {
	const response = await fetchDatabaseRest(INCARGO_ROOT_PATH);
	if (!response.ok) {
		throw new Error("년도 목록 조회에 실패했습니다.");
	}
	const yearKeys = await response.json();
	state.scheduleYears = Object.keys(yearKeys ?? {})
		.filter((key) => /^\d{4}$/.test(key))
		.sort((a, b) => Number(b) - Number(a));
}

function collectScheduleRecords(node, path, records = []) {
	if (!node || typeof node !== "object") {
		return records;
	}
	if ("keyValue" in node || "refValue" in node) {
		records.push({ ...node, _path: path });
		return records;
	}
	Object.entries(node).forEach(([key, child]) => collectScheduleRecords(child, `${path}/${key}`, records));
	return records;
}

async function loadScheduleMonths(year) {
	const response = await fetchDatabaseRest(`${INCARGO_ROOT_PATH}/${year}`);
	if (!response.ok) {
		throw new Error("월 목록 조회에 실패했습니다.");
	}
	const monthKeys = await response.json();
	return Object.keys(monthKeys ?? {})
		.filter((key) => /^\d{2}$/.test(key))
		.sort();
}

async function loadScheduleMonthRecords(year, month) {
	const monthPath = `${INCARGO_ROOT_PATH}/${year}/${month}`;
	const snapshot = await get(ref(state.database, monthPath));
	return collectScheduleRecords(snapshot.exists() ? snapshot.val() : null, monthPath);
}

async function loadUndecidedScheduleRecords() {
	const undecidedPath = `${INCARGO_ROOT_PATH}/un_date`;
	const snapshot = await get(ref(state.database, undecidedPath));
	return collectScheduleRecords(snapshot.exists() ? snapshot.val() : null, undecidedPath)
		.map((record) => ({ ...record, date: UNDECIDED_DATE }));
}

function getInitialScheduleMonth(months) {
	const today = getTodayDateString();
	const currentMonth = today.slice(5, 7);
	if (state.scheduleYear === today.slice(0, 4) && months.includes(currentMonth)) {
		return currentMonth;
	}
	return months[months.length - 1] || "";
}

function renderLoadedScheduleRows(scrollToToday) {
	const { scheduleMonths, scheduleLoadedStart, scheduleLoadedEnd } = state;
	const records = [];
	for (let index = scheduleLoadedStart; index <= scheduleLoadedEnd && index >= 0; index += 1) {
		records.push(...(state.scheduleRecordsByMonth[scheduleMonths[index]] ?? []));
	}
	state.scheduleLoadedRecords = [...state.undecidedRecords, ...records];
	renderScheduleRows(state.scheduleLoadedRecords, scrollToToday);
}

function getScheduleFilterValues(key) {
	const values = new Set(state.scheduleLoadedRecords.map((record) => String(record[key] ?? "")));
	return Array.from(values).sort((a, b) => a.localeCompare(b, "ko"));
}

function matchesScheduleColumnFilters(record) {
	for (const [key, selectedValues] of state.scheduleColumnFilters) {
		if (!selectedValues.has(String(record[key] ?? ""))) {
			return false;
		}
	}
	return true;
}

function closeColumnFilterPanel() {
	document.querySelector(".column-filter-panel")?.remove();
}

function openColumnFilterPanel(th) {
	const key = th.dataset.key;
	const wasOpenForKey = document.querySelector(".column-filter-panel")?.dataset.key === key;
	closeColumnFilterPanel();
	if (wasOpenForKey) {
		return;
	}

	const values = getScheduleFilterValues(key);
	const selectedValues = state.scheduleColumnFilters.get(key);
	const panel = document.createElement("div");
	panel.className = "column-filter-panel";
	panel.dataset.key = key;
	panel.innerHTML = `
		<div class="column-filter-actions">
			<button type="button" data-action="all">전체 표시</button>
			<button type="button" data-action="clear">선택 해제</button>
			<button type="button" data-action="close">닫기</button>
		</div>
		<div class="column-filter-options">
			${values
				.map((value, index) => `<label><input type="checkbox" data-index="${index}"${!selectedValues || selectedValues.has(value) ? " checked" : ""}><span>${escapeHtml(value || "(빈 값)")}</span></label>`)
				.join("")}
		</div>
	`;
	document.body.append(panel);
	const rect = th.getBoundingClientRect();
	panel.style.top = `${rect.bottom}px`;
	panel.style.left = `${Math.max(0, Math.min(rect.left, window.innerWidth - panel.offsetWidth))}px`;

	panel.addEventListener("change", () => {
		const checkedValues = Array.from(panel.querySelectorAll("input[type=checkbox]"))
			.filter((checkbox) => checkbox.checked)
			.map((checkbox) => values[Number(checkbox.dataset.index)]);
		if (checkedValues.length === values.length) {
			state.scheduleColumnFilters.delete(key);
		} else {
			state.scheduleColumnFilters.set(key, new Set(checkedValues));
		}
		renderLoadedScheduleRows(false);
	});
	panel.addEventListener("click", (event) => {
		const action = event.target.closest("[data-action]")?.dataset.action;
		if (action === "all") {
			state.scheduleColumnFilters.delete(key);
			panel.querySelectorAll("input[type=checkbox]").forEach((checkbox) => {
				checkbox.checked = true;
			});
			renderLoadedScheduleRows(false);
		} else if (action === "clear") {
			state.scheduleColumnFilters.set(key, new Set());
			panel.querySelectorAll("input[type=checkbox]").forEach((checkbox) => {
				checkbox.checked = false;
			});
			renderLoadedScheduleRows(false);
		} else if (action === "close") {
			closeColumnFilterPanel();
		}
	});
}

app.addEventListener("click", (event) => {
	const th = event.target.closest(".schedule-table thead th[data-key]");
	if (th) {
		openColumnFilterPanel(th);
	}
});

document.addEventListener("click", (event) => {
	if (!event.target.closest(".column-filter-panel, .schedule-table thead th[data-key]")) {
		closeColumnFilterPanel();
	}
});

async function extendScheduleMonths(direction) {
	const generation = state.scheduleRequestId;
	if (state.scheduleBusy || state.scheduleLoadedStart < 0) {
		return;
	}
	const nextIndex = direction > 0 ? state.scheduleLoadedEnd + 1 : state.scheduleLoadedStart - 1;
	const month = state.scheduleMonths[nextIndex];
	if (month === undefined) {
		return;
	}

	state.scheduleBusy = true;
	try {
		if (!state.scheduleRecordsByMonth[month]) {
			const records = await loadScheduleMonthRecords(state.scheduleYear, month);
			if (generation !== state.scheduleRequestId) {
				return;
			}
			state.scheduleRecordsByMonth[month] = records;
		}
		if (generation !== state.scheduleRequestId) {
			return;
		}
		if (direction > 0) {
			state.scheduleLoadedEnd = nextIndex;
		} else {
			state.scheduleLoadedStart = nextIndex;
		}
		const section = app.querySelector(".app-schedule");
		const previousHeight = section?.scrollHeight ?? 0;
		renderLoadedScheduleRows(false);
		if (section && direction < 0) {
			section.scrollTop += section.scrollHeight - previousHeight;
		}
	} catch (error) {
		console.error(error);
	} finally {
		if (generation === state.scheduleRequestId) {
			state.scheduleBusy = false;
		}
	}
}

function getScheduleRecordDate(record) {
	const dateMatch = [record.date, record.keyValue]
		.map((value) => String(value ?? "").match(/\d{4}-\d{2}-\d{2}/))
		.find(Boolean);
	return dateMatch ? dateMatch[0] : "";
}

function formatDateString(date) {
	const month = String(date.getMonth() + 1).padStart(2, "0");
	const day = String(date.getDate()).padStart(2, "0");
	return `${date.getFullYear()}-${month}-${day}`;
}

function getTodayDateString() {
	return formatDateString(new Date());
}

// Gathers each date + container group together (at its first row's position), with Spec 0 rows moved after the others.
function moveZeroSpecRowsToEnd(items) {
	const containerKeyOf = ({ record, date }) => {
		const container = String(record.container ?? "").trim();
		return container ? `${date}|${container}` : null;
	};
	const isZeroSpec = ({ record }) => String(record.spec ?? "").trim() === "0";
	const groups = new Map();
	items.forEach((item) => {
		const key = containerKeyOf(item);
		if (key) {
			groups.set(key, [...(groups.get(key) ?? []), item]);
		}
	});
	const placed = new Set();
	const result = [];
	items.forEach((item) => {
		const key = containerKeyOf(item);
		if (!key) {
			result.push(item);
			return;
		}
		if (placed.has(key)) {
			return;
		}
		placed.add(key);
		const group = groups.get(key);
		// Within a container group: Plt ascending with Plt 0 last; spec 0 rows stay after the others.
		const pltOf = ({ record }) => Number(String(record.Pqty ?? "").replace(/[^0-9.-]/g, "")) || 0;
		const isZeroPlt = (member) => !(pltOf(member) > 0);
		const byPlt = (a, b) => Number(isZeroPlt(a)) - Number(isZeroPlt(b)) || pltOf(a) - pltOf(b);
		result.push(
			...group.filter((member) => !isZeroSpec(member)).sort(byPlt),
			...group.filter(isZeroSpec).sort(byPlt)
		);
	});
	return result;
}

function renderScheduleRows(records, scrollToToday) {
	const tbody = app.querySelector("#schedule-tbody");
	if (!tbody) {
		return;
	}
	const keys = Array.from(app.querySelectorAll(".schedule-table thead th")).map((th) => th.dataset.key || "");
	app.querySelectorAll(".schedule-table thead th[data-key]").forEach((th) => {
		th.classList.toggle("filter-active", state.scheduleColumnFilters.has(th.dataset.key));
	});
	const sortedRecords = moveZeroSpecRowsToEnd(records
		.filter(matchesScheduleColumnFilters)
		.map((record) => ({ record, date: getScheduleRecordDate(record), undecided: record.date === UNDECIDED_DATE }))
		.sort((a, b) => Number(a.undecided) - Number(b.undecided) || (a.date || "\uffff").localeCompare(b.date || "\uffff")));
	const containerFields = ["container"];
	const blFieldsFor = ({ record }) =>
		record.consignee === "코만" ? ["container", "consignee", "bl", "description"] : ["consignee", "bl", "description"];
	const blSignature = (item) => [item.date, ...blFieldsFor(item).map((key) => String(item.record[key] ?? ""))].join("|");
	const blRuns = (() => {
		const starts = [];
		const sizes = new Map();
		sortedRecords.forEach((item, index) => {
			const same = index > 0 && blSignature(item) === blSignature(sortedRecords[index - 1]);
			starts[index] = same ? starts[index - 1] : index;
			sizes.set(starts[index], (sizes.get(starts[index]) ?? 0) + 1);
		});
		return { starts, sizes };
	})();
	const containerRuns = (() => {
		const starts = [];
		const sizes = new Map();
		const firstIndexByKey = new Map();
		sortedRecords.forEach(({ record, date }, index) => {
			const container = String(record.container ?? "").trim();
			if (!container) {
				starts[index] = index;
				sizes.set(index, 1);
				return;
			}
			const key = `${date}|${container}`;
			if (!firstIndexByKey.has(key)) {
				firstIndexByKey.set(key, index);
			}
			const start = firstIndexByKey.get(key);
			starts[index] = start;
			sizes.set(start, (sizes.get(start) ?? 0) + 1);
		});
		return { starts, sizes };
	})();
	const specIndex = keys.indexOf("spec");
	const runKey = (prefix, { record, date }, fields) =>
		[prefix, date, ...fields.map((key) => record[key] ?? "")].join("|");
	const dateBandIndexByDate = new Map();
	sortedRecords.forEach(({ date }) => {
		if (!dateBandIndexByDate.has(date)) {
			dateBandIndexByDate.set(date, dateBandIndexByDate.size);
		}
	});
	state.scheduleRowRecords = new Map(sortedRecords.map(({ record }) => [record._path, record]));

	tbody.innerHTML = sortedRecords.length
		? sortedRecords
				.map((item, index) => {
					const { record, date } = item;
					const aStart = containerRuns.starts[index];
					const bStart = blRuns.starts[index];
					const aKey = containerRuns.sizes.get(aStart) > 1 ? runKey("a", sortedRecords[aStart], containerFields) : "";
					const bKey = !aKey && blRuns.sizes.get(bStart) > 1 ? runKey("b", sortedRecords[bStart], blFieldsFor(sortedRecords[bStart])) : "";
					const aIsChild = aStart !== index;
					const bIsChild = bStart !== index;
					const aHasChildren = Boolean(aKey) && !aIsChild;
					const bHasChildren = Boolean(bKey) && !bIsChild;
					const aExpanded = state.expandedScheduleGroups.has(aKey);
					const bExpanded = state.expandedScheduleGroups.has(bKey);
					const bCount = blRuns.sizes.get(bStart);
					const aCount = containerRuns.sizes.get(aStart);
					const blDiffers = Boolean(aKey) && aIsChild && record.bl !== sortedRecords[aStart].record.bl;
					const selectHtml = state.scheduleListMode
						? `<input type="radio" class="schedule-select" data-path="${escapeHtml(record._path)}"${state.scheduleSelection.has(record._path) ? " checked" : ""}>`
						: "";

					const dateBand = dateBandIndexByDate.get(date) % 2 === 0 ? "date-band-even" : "date-band-odd";
					const classes = [dateBand];
					if (item.undecided) {
						classes.push("undecided-row");
					}
					if (index > 0 && sortedRecords[index - 1].date !== date) {
						classes.push("date-break");
					}
					if (index === sortedRecords.length - 1 || sortedRecords[index + 1].date !== date) {
						classes.push("date-block-end");
					}
					if (aKey) {
						classes.push("same-group", aIsChild ? "group-child" : "group-parent");
					}
					if (bKey) {
						classes.push("bl-group");
					}
					const attrs = [`data-date="${date}"`, `data-path="${escapeHtml(record._path)}"`];
					if (aIsChild) {
						attrs.push(`data-a-key="${escapeHtml(aKey)}"`);
					}
					if (aKey) {
						attrs.push(`data-a-group="1"`);
					}
					if (bIsChild) {
						attrs.push(`data-b-key="${escapeHtml(bKey)}"`);
					}
					if (bHasChildren) {
						attrs.push(`data-count="${bCount}"`);
					}
					if ((aIsChild && !aExpanded) || (bIsChild && !bExpanded && !aKey)) {
						attrs.push("hidden");
					}
					const groupKey = aKey || bKey;
					if (groupKey) {
						attrs.push(`data-group="${escapeHtml(groupKey)}"`);
					}
					if (classes.length) {
						attrs.push(`class="${classes.join(" ")}"`);
					}

					const toggleButton = (key, expanded) =>
						`<button type="button" class="group-toggle" data-group-key="${escapeHtml(key)}" aria-expanded="${expanded}">${expanded ? "-" : "+"}</button>`;
					const cells = keys
						.map((key, cellIndex) => {
							const toggles = key === "container" && bHasChildren
								? toggleButton(bKey, bExpanded)
								: key === "description" && aHasChildren
									? toggleButton(aKey, aExpanded)
									: "";
							if (cellIndex === specIndex && bHasChildren) {
								const original = escapeHtml(record[key] ?? "");
								const shown = bExpanded ? original : escapeHtml(`${record[key] ?? ""}*${bCount}대`);
								return `<td data-original="${original}">${shown}</td>`;
							}
							const emphasized = (key === "container" && bKey) || (key === "description" && aKey) || (key === "bl" && blDiffers);
							const cellClasses = [emphasized ? "group-emphasis" : ""];
							if (key === "description" && emphasized) {
								cellClasses.push("fit-text");
							}
							if (key === "container" && bKey && record.working === "") {
								if (bExpanded) {
									cellClasses.push("working-alert");
								}
								return `<td data-working-empty="1" class="${cellClasses.filter(Boolean).join(" ")}">${toggles}${escapeHtml(record[key] ?? "")}</td>`;
							}
							const text = key === "description" && aHasChildren ? `${record[key] ?? ""}외${aCount}건` : (record[key] ?? "");
							const classAttr = cellClasses.some(Boolean) ? ` class="${cellClasses.filter(Boolean).join(" ")}"` : "";
							return `<td${classAttr}>${cellIndex === 0 ? selectHtml : ""}${toggles}${key ? escapeHtml(text) : ""}</td>`;
						})
						.join("");
					return `<tr ${attrs.join(" ")}>${cells}</tr>`;
				})
				.join("")
		: `<tr><td class="empty" colspan="${keys.length}">데이터가 없습니다.</td></tr>`;

	tbody.querySelectorAll("td.fit-text").forEach((cell) => {
		cell.style.fontSize = "";
		const style = getComputedStyle(cell);
		const available = cell.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight);
		const range = document.createRange();
		range.selectNodeContents(cell);
		let size = parseFloat(style.fontSize);
		while (range.getBoundingClientRect().width > available && size > 8) {
			size -= 0.5;
			cell.style.fontSize = `${size}px`;
		}
	});

	tbody.onclick = (event) => {
		const select = event.target.closest(".schedule-select");
		if (select) {
			handleScheduleSelect(select);
			return;
		}
		const toggle = event.target.closest(".group-toggle");
		if (!toggle) {
			return;
		}
		setScheduleGroupExpanded(tbody, toggle.dataset.groupKey, !state.expandedScheduleGroups.has(toggle.dataset.groupKey));
	};

	const scrollContainer = app.querySelector(".app-schedule");
	const todayRow = Array.from(tbody.querySelectorAll("tr[data-date]")).find(
		(row) => !row.hidden && row.dataset.date >= getTodayDateString()
	);
	if (scrollToToday && scrollContainer && todayRow) {
		const headerHeight = app.querySelector(".schedule-table thead")?.getBoundingClientRect().height ?? 0;
		const offset = todayRow.getBoundingClientRect().top - scrollContainer.getBoundingClientRect().top;
		scrollContainer.scrollTop += offset - headerHeight;
	}
}


function setScheduleGroupExpanded(tbody, groupKey, expanded) {
	if (expanded) {
		state.expandedScheduleGroups.add(groupKey);
	} else {
		state.expandedScheduleGroups.delete(groupKey);
	}
	const toggle = Array.from(tbody.querySelectorAll(".group-toggle")).find((button) => button.dataset.groupKey === groupKey);
	if (toggle) {
		toggle.setAttribute("aria-expanded", String(expanded));
		toggle.textContent = expanded ? "-" : "+";
	}
	tbody.querySelectorAll("tr[data-a-key], tr[data-b-key]").forEach((row) => {
		row.hidden = Boolean(
			(row.dataset.aKey && !state.expandedScheduleGroups.has(row.dataset.aKey)) ||
			(row.dataset.bKey && !row.dataset.aGroup && !state.expandedScheduleGroups.has(row.dataset.bKey))
		);
	});
	const parentRow = toggle?.closest("tr");
	const specIndex = Array.from(tbody.closest("table")?.querySelectorAll("thead th") ?? []).findIndex((th) => th.dataset.key === "spec");
	if (parentRow && groupKey.startsWith("b|") && specIndex >= 0) {
		const specCell = parentRow.cells[specIndex];
		specCell.textContent = expanded ? specCell.dataset.original : `${specCell.dataset.original}*${parentRow.dataset.count}대`;
	}
	if (parentRow && groupKey.startsWith("b|")) {
		const groupRows = [parentRow, ...[...tbody.querySelectorAll("tr[data-b-key]")].filter((row) => row.dataset.bKey === groupKey)];
		groupRows.forEach((row) => row.querySelector("td[data-working-empty]")?.classList.toggle("working-alert", expanded));
	}
}

function handleScheduleGroupSelect(radio, groupKey) {
	const tbody = radio.closest("tbody");
	const members = Array.from(tbody.querySelectorAll("tr[data-group]")).filter((row) => row.dataset.group === groupKey);
	const selecting = !state.scheduleSelection.has(radio.dataset.path);
	members.forEach((row) => {
		const path = row.dataset.path;
		if (selecting) {
			const record = state.scheduleRowRecords.get(path);
			if (record) {
				state.scheduleSelection.set(path, record);
			}
		} else {
			state.scheduleSelection.delete(path);
		}
		const input = row.querySelector(".schedule-select");
		if (input) {
			input.checked = selecting;
		}
	});
	if (selecting && !state.expandedScheduleGroups.has(groupKey)) {
		setScheduleGroupExpanded(tbody, groupKey, true);
	}
	updateListModeControls();
}

function getScheduleRecordData(record) {
	const { _path, ...data } = record;
	return data;
}

// Builds BaseRef/consigneeRef as { [consignee]: description } from the InCargo leaf records of a year.
// Run from the browser console: window.syncConsigneeRef("2026")
async function syncConsigneeRef(year = "2026") {
	const snapshot = await get(ref(state.database, `${INCARGO_ROOT_PATH}/${year}`));
	const records = collectScheduleRecords(snapshot.val(), `${INCARGO_ROOT_PATH}/${year}`);
	const consigneeMap = {};
	records.forEach(({ consignee, description }) => {
		const key = String(consignee ?? "").trim();
		const value = String(description ?? "").trim();
		if (key && value && !/[.#$\[\]\/]/.test(key)) {
			consigneeMap[key] = value;
		}
	});
	await update(ref(state.database, "DeptName/WareHouseDept2/BaseRef/consigneeRef"), consigneeMap);
	return consigneeMap;
}
window.syncConsigneeRef = syncConsigneeRef;

// Moves every child of InCargo/Consignee into BaseRef/consigneeRef in one atomic multi-path update.
// Run from the browser console: window.moveConsigneeNodes()
async function moveConsigneeNodes() {
	const basePath = "DeptName/WareHouseDept2";
	const snapshot = await get(ref(state.database, `${basePath}/InCargo/Consignee`));
	const children = snapshot.val() ?? {};
	const keys = Object.keys(children);
	if (!keys.length) {
		return 0;
	}
	const updates = { [`${basePath}/InCargo/Consignee`]: null };
	keys.forEach((key) => {
		updates[`${basePath}/BaseRef/consigneeRef/${key}`] = children[key];
	});
	await update(ref(state.database), updates);
	return keys.length;
}
window.moveConsigneeNodes = moveConsigneeNodes;

function getScheduleRecordError(record) {
	const isUndecided = record.date === UNDECIDED_DATE;
	if ((!isUndecided && !/^\d{4}-\d{2}-\d{2}$/.test(record.date ?? "")) || !record.consignee) {
		return "Date(YYYY-MM-DD)와 화주를 확인해 주세요.";
	}
	if (/[.#$[\]/]/.test(record.consignee)) {
		return "화주명에는 . # $ [ ] / 를 사용할 수 없습니다.";
	}
	if (/[.#$[\]/]/.test(getScheduleNodeKey(record))) {
		return "BL·품명·수량에는 . # $ [ ] / 를 사용할 수 없습니다.";
	}
	if (record.incargo && !/[GN]$/.test(record.incargo)) {
		return "Ea 수량을 입력했으면 G/N 중 하나를 선택해 주세요.";
	}
	return "";
}

function buildScheduleRecordPath(date, consignee, recordKey) {
	if (date === UNDECIDED_DATE) {
		return `${INCARGO_ROOT_PATH}/un_date/${consignee}/${recordKey}`;
	}
	return `${INCARGO_ROOT_PATH}/${date.slice(0, 4)}/${date.slice(5, 7)}/${date.slice(8, 10)}/${consignee}/${recordKey}`;
}

function getScheduleNodeKey(record) {
	// Firebase keys cannot contain . # $ [ ] / and line breaks.
	const clean = (value) => String(value ?? "").replace(/[.#$[\]/\r\n]+/g, " ").replace(/\s+/g, " ").trim();
	return `${record.date}_${clean(record.bl)}_${clean(record.description)}_${clean(record.container)}_${clean(record.count)}_Container`;
}

function buildScheduleNodeValue(record) {
	const { _path, keyValue, refValue, ...data } = record;
	const fullPath = buildScheduleRecordPath(record.date, record.consignee, getScheduleNodeKey(record));
	return { ...data, refValue: fullPath };
}

// Returns the records whose target node already exists in Firebase.
async function findExistingScheduleRecords(records) {
	const existing = [];
	for (const record of records) {
		const snapshot = await get(ref(state.database, buildScheduleRecordPath(record.date, record.consignee, getScheduleNodeKey(record))));
		if (snapshot.exists()) {
			existing.push(record);
		}
	}
	return existing;
}

// Asks before overwriting existing records. Returns true when saving may continue.
function confirmOverwriteScheduleRecords(existing) {
	if (!existing.length) {
		return true;
	}
	const names = existing.map((record) => record.description).join(", ");
	return window.confirm(`이미 등록된 품명 ${existing.length}건을 덮어씁니다.\n\n${names}\n\n계속하시겠습니까?`);
}

// Writes records one node at a time. onProgress(index) is called before each write.
async function writeScheduleRecords(records, onProgress) {
	for (const [index, record] of records.entries()) {
		onProgress?.(index);
		await set(
			ref(state.database, buildScheduleRecordPath(record.date, record.consignee, getScheduleNodeKey(record))),
			{ ...buildScheduleNodeValue(record), working: "" }
		);
	}
}

function getSelectedScheduleRecords() {
	return Array.from(state.scheduleSelection.values()).sort(
		(a, b) => getScheduleRecordDate(a).localeCompare(getScheduleRecordDate(b)) || a._path.localeCompare(b._path)
	);
}

function updateListModeControls() {
	const mode = state.scheduleListMode;
	app.querySelectorAll("#list-mode-btn").forEach((button) => {
		button.classList.toggle("active", button.dataset.mode === mode);
	});
	app.querySelectorAll("tr[data-path]").forEach((row) => {
		row.classList.toggle("schedule-row-selected", state.scheduleSelection.has(row.dataset.path));
	});
	const countText = `${LIST_MODE_LABELS[mode] ?? ""} 선택 ${state.scheduleSelection.size}건`;
	const panel = ensureListActionPanel();
	panel.hidden = !mode;
	panel.querySelector(".list-action-count").textContent = countText;
}

function setListMode(mode) {
	state.scheduleListMode = state.scheduleListMode === mode ? null : mode;
	state.scheduleSelection = new Map();
	updateListModeControls();
	renderLoadedScheduleRows(false);
}

function handleScheduleSelect(radio) {
	const path = radio.dataset.path;
	const row = radio.closest("tr");
	const groupKey = row?.dataset.group;
	if (groupKey && !row.hasAttribute("data-a-key") && !row.hasAttribute("data-b-key")) {
		handleScheduleGroupSelect(radio, groupKey);
		return;
	}
	if (state.scheduleSelection.has(path)) {
		state.scheduleSelection.delete(path);
		radio.checked = false;
		updateListModeControls();
		return;
	}
	const record = state.scheduleRowRecords.get(path);
	if (!record) {
		radio.checked = false;
		return;
	}
	state.scheduleSelection.set(path, record);
	radio.checked = true;
	updateListModeControls();
}

function ensureListActionPanel() {
	let panel = document.querySelector(".list-action-panel");
	if (!panel) {
		panel = document.createElement("div");
		panel.className = "list-action-panel";
		panel.hidden = true;
		panel.innerHTML = `<span class="list-action-count"></span><button type="button" class="list-action-cancel">취소</button><button type="button" class="list-action-complete">선택 완료</button>`;
		panel.querySelector(".list-action-cancel").addEventListener("click", cancelListMode);
		panel.querySelector(".list-action-complete").addEventListener("click", completeListAction);
		document.body.append(panel);
	}
	return panel;
}

function cancelListMode() {
	setListMode(null);
}

async function moveScheduleRecordToRecycleBin(record) {
	await push(ref(state.database, RECYCLEBIN_PATH), { ...getScheduleRecordData(record), deletedFrom: record._path });
	await remove(ref(state.database, record._path));
}

function openScheduleEditPopup(record, sequence) {
	const data = getScheduleRecordData(record);
	const title = [data.date, data.consignee, data.container, data.bl, data.spec, data.description]
		.map((value) => value ?? "")
		.join("_") + `+(${sequence})`;
	const fieldsHtml = buildFieldsWithQuantityHtml((key) => data[key] ?? "");

	const overlay = document.createElement("div");
	overlay.className = "row-edit-overlay edit-record-overlay";
	overlay.innerHTML = `
		<div class="row-edit-popup" role="dialog" aria-modal="true" aria-label="${escapeHtml(title)}">
			<header class="row-edit-header">${escapeHtml(title)}</header>
			<div class="row-edit-body">${fieldsHtml}</div>
			<footer class="row-edit-footer">
				<span class="new-record-message"></span>
				<button type="button" class="edit-record-cancel">취소</button>
				<button type="button" class="edit-record-continuous">연속수정</button>
				<button type="button" class="edit-record-reregister">재등록</button>
				<button type="button" class="row-edit-save edit-record-save">수정</button>
			</footer>
		</div>
	`;
	document.body.append(overlay);
	bindScheduleFieldEvents(overlay);
	makePopupDraggable(overlay);
	overlay.querySelector(".row-edit-input")?.focus();

	return new Promise((resolve) => {
		const close = (result) => {
			overlay.remove();
			resolve(result);
		};
		const showMessage = (message) => {
			overlay.querySelector(".new-record-message").textContent = message;
		};
		const submit = async (action) => {
			const values = { ...data, ...collectFormValues(overlay) };
			const error = getScheduleRecordError(values);
			if (error) {
				showMessage(error);
				return;
			}
			if (action === "reregister") {
				const existing = await findExistingScheduleRecords([values]);
				if (existing.length) {
					showMessage("같은 키의 자료가 이미 있어 재등록할 수 없습니다. 날짜·BL·품명·수량 중 하나를 변경해 주세요.");
					return;
				}
			}
			close({ values, action });
		};
		overlay.addEventListener("click", (event) => {
			if (event.target.closest(".edit-record-cancel")) {
				close(null);
			} else if (event.target.closest(".edit-record-continuous")) {
				submit("continuous");
			} else if (event.target.closest(".edit-record-reregister")) {
				submit("reregister");
			} else if (event.target.closest(".edit-record-save")) {
				submit("save");
			}
		});
	});
}

// Stores { layout, grocery } under BaseRef/consigneeRef/{consignee}/{description}.
// grocery is taken from the G/N suffix of incargo and defaults to "G" when no suffix exists.
async function registerConsigneeDescriptionRef(values) {
	const consignee = String(values.consignee ?? "").trim();
	const description = String(values.description ?? "").trim();
	if (!consignee || !description) {
		return;
	}
	const refValue = {
		layout: String(values.layout ?? "").trim(),
		grocery: /[GN]$/.test(values.incargo ?? "") ? values.incargo.slice(-1) : "G",
	};
	await update(ref(state.database, `DeptName/WareHouseDept2/BaseRef/consigneeRef/${consignee}/${description}`), refValue);
	consigneeDescriptionCache.delete(consignee);
}

async function registerEditedScheduleRecordCopy(values) {
	await set(
		ref(state.database, buildScheduleRecordPath(values.date, values.consignee, getScheduleNodeKey(values))),
		buildScheduleNodeValue(values)
	);
	await registerConsigneeDescriptionRef(values);
}

async function saveEditedScheduleRecord(record, values) {
	await moveScheduleRecordToRecycleBin(record);
	await registerEditedScheduleRecordCopy(values);
}

function getReportTotalMap() {
	const map = new Map();
	const doc = app.querySelector(".report-frame")?.contentDocument;
	if (!doc) {
		return map;
	}
	const readQty = (cell) => {
		const origin = cell?.querySelector(".qty-origin")?.value ?? cell?.dataset.original ?? cell?.textContent;
		return String(origin ?? "").replace(/\D/g, "");
	};
	doc.querySelectorAll("#description-body tr:not(.total)").forEach((row) => {
		const qtyCells = row.querySelectorAll("td.qty");
		if (!qtyCells.length) {
			return;
		}
		const blClass = row.className.trim().split(/\s+/)[0] ?? "";
		const description = String(row.cells[2]?.textContent ?? "").trim();
		map.set(`${blClass}|${description}`, { ea: readQty(qtyCells[0]), plt: readQty(qtyCells[1]) });
	});
	return map;
}

async function registerStockFromReport(records) {
	if (!records.length) {
		window.alert("선택된 목록이 없습니다.");
		return;
	}
	const consignee = String(records[0].consignee ?? "").trim();
	if (!consignee || /[.#$[\]/]/.test(consignee)) {
		window.alert("화주명을 확인해 주세요. (. # $ [ ] / 사용 불가)");
		return;
	}
	const reportTotalMap = getReportTotalMap();
	const entries = records.map((record) => {
		const date = record.date ?? "";
		const bl = String(record.bl ?? "").trim();
		const description = String(record.description ?? "").trim();
		const key = [date, bl, description].join("_").replace(/^_+|_+$/g, "").replace(/_+/g, "_");
		const quantityOrZero = (value) => (String(value ?? "").trim() === "" ? "0" : String(value).trim());
		const reportTotal = reportTotalMap.get(`${bl.replace(/\s+/g, "-")}|${description}`);
		const reportEa = quantityOrZero(reportTotal?.ea);
		const reportPlt = quantityOrZero(reportTotal?.plt);
		const value = {
			BL: bl,
			내국관리번호: "",
			"반입수량(EA)": reportEa,
			"반입수량(PLT)": reportPlt,
			반입일: date,
			보관료발생일: "",
			"보관요율(팔렛트당)": "",
			"부족수량(SHORTAGE)_EA": "0",
			비고: "",
			"사용 팔렛트 입고수량": "",
			유통기한: "",
			재고이관일: "",
			"적재수량(PLT당)": "0",
			"총재고수량(EA)": reportEa,
			"총재고수량(PLT)": "0",
			"출고가능수량(EA)": "0",
			"출고가능수량(PLT)": "0",
			"파손수량(EA)": "0",
			"파손수량(PLT)": "0",
			"파손출고수량(EA)": "0",
			"팔렛트 보관료": "",
			"팔렛트 유형": "",
			품목: description,
			프리타임: "",
		};
		return { key, path: key ? `${FIREBASE_DB_ROOT_PATH}/${consignee}/${key}` : "", value };
	}).filter((entry) => entry.key);
	if (!entries.length) {
		window.alert("저장할 키를 만들 수 없습니다.");
		return;
	}
	const invalid = entries.find((entry) => /[.#$[\]/\r\n]/.test(entry.key));
	if (invalid) {
		window.alert(`키에 사용할 수 없는 문자가 있습니다: ${invalid.key}`);
		return;
	}
	const existing = [];
	for (const entry of entries) {
		const snapshot = await get(ref(state.database, entry.path));
		if (snapshot.exists()) {
			existing.push(entry.key);
		}
	}
	const previews = entries.map((entry) => `- ${entry.path}\n  ${JSON.stringify(entry.value)}`).join("\n");
	const warning = existing.length ? `\n\n※ 이미 존재하여 덮어쓰는 키 ${existing.length}건:\n${existing.join("\n")}` : "";
	if (!window.confirm(`아래 ${entries.length}건을 서버에 저장하시겠습니까?\n\n${previews}${warning}`)) {
		return;
	}
	try {
		for (const entry of entries) {
			await set(ref(state.database, entry.path), entry.value);
		}
		window.alert(`${entries.length}건 저장되었습니다.`);
	} catch (error) {
		window.alert(error.message || "저장 중 오류가 발생했습니다.");
	}
}

function getScheduleConfirmLabel(record) {
	const data = getScheduleRecordData(record);
	return [data.date, data.consignee, data.container, data.bl].map((value) => value ?? "").join("_");
}

async function completeListAction() {
	const mode = state.scheduleListMode;
	const records = getSelectedScheduleRecords();
	if (!mode) {
		return;
	}
	if (!records.length) {
		window.alert("선택된 목록이 없습니다.");
		return;
	}

	if (mode === "report") {
		state.scheduleListMode = null;
		state.scheduleSelection = new Map();
		updateListModeControls();
		const pckGcntByBl = await fetchPckGcntByBl(records.map((record) => record.bl));
		createReportTab(records.map(({ date, consignee, bl, description, container, count, spec, incargo, Pqty }) => ({ date, consignee, bl, description, container, count, spec, incargo, Pqty, systemQty: pckGcntByBl.get(String(bl ?? "").trim()) ?? "" })));
		return;
	}

	const actionLabel = mode === "delete" ? "삭제" : "수정";
	const listText = records.map((record, index) => `${index + 1}. ${getScheduleConfirmLabel(record)}`).join("\n");
	if (!window.confirm(`선택한 ${records.length}건을 ${actionLabel}하시겠습니까?\n\n반입일_화주_Container_BL\n${listText}`)) {
		return;
	}

	try {
		if (mode === "delete") {
			for (const record of records) {
				await moveScheduleRecordToRecycleBin(record);
			}
		} else {
			for (const [index, record] of records.entries()) {
				const result = await openScheduleEditPopup(record, index + 1);
				if (!result) {
					continue;
				}
				if (result.action === "reregister") {
					await registerEditedScheduleRecordCopy(result.values);
					continue;
				}
				await saveEditedScheduleRecord(record, result.values);
				if (result.action === "continuous") {
					const original = getScheduleRecordData(record);
					const changed = Object.fromEntries(
						Object.entries(result.values).filter(([key, value]) => (value ?? "") !== (original[key] ?? ""))
					);
					const restTargets = records.slice(index + 1).map((restRecord) => ({
						record: restRecord,
						values: { ...getScheduleRecordData(restRecord), ...changed },
					}));
					for (const target of restTargets) {
						const error = getScheduleRecordError(target.values);
						if (error) {
							throw new Error(`${target.values.date ?? ""} ${target.values.consignee ?? ""}: ${error}`);
						}
					}
					for (const target of restTargets) {
						await saveEditedScheduleRecord(target.record, target.values);
					}
					break;
				}
			}
		}
	} catch (error) {
		window.alert(error.message || "처리 중 오류가 발생했습니다.");
	}

	state.scheduleListMode = null;
	state.scheduleSelection = new Map();
	updateListModeControls();
	await loadScheduleView({ refresh: true });
}

function exportScheduleTableToExcel() {
	const table = app.querySelector(".schedule-table");
	if (!table) {
		window.alert("스케줄 표가 없습니다.");
		return;
	}
	const headerCells = Array.from(table.querySelectorAll("thead th")).map((th) => th.textContent.trim());
	const bodyRows = Array.from(table.querySelectorAll("tbody tr"))
		.filter((row) => !row.hidden && !row.querySelector("td.empty"))
		.map((row) =>
			Array.from(row.cells).map((cell) => {
				const clone = cell.cloneNode(true);
				clone.querySelectorAll(".group-toggle, input").forEach((element) => element.remove());
				return clone.textContent.trim();
			})
		);
	const toRowXml = (cells) =>
		`<Row>${cells.map((value) => `<Cell><Data ss:Type="String">${escapeHtml(value)}</Data></Cell>`).join("")}</Row>`;
	const workbookXml = `<?xml version="1.0" encoding="UTF-8"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
<Worksheet ss:Name="스케줄"><Table>${[headerCells, ...bodyRows].map(toRowXml).join("")}</Table></Worksheet>
</Workbook>`;

	const blob = new Blob([workbookXml], { type: "application/vnd.ms-excel;charset=utf-8" });
	const url = URL.createObjectURL(blob);
	const link = document.createElement("a");
	link.href = url;
	link.download = `스케줄_${state.scheduleYear || "export"}_${getTodayDateString()}.xls`;
	document.body.append(link);
	link.click();
	link.remove();
	URL.revokeObjectURL(url);
}

async function loadScheduleView({ refresh = false } = {}) {
	const requestId = ++state.scheduleRequestId;
	const isStale = () => requestId !== state.scheduleRequestId;
	const showMessage = (message) => {
		const section = app.querySelector(".app-schedule");
		if (section) {
			section.innerHTML = `<p class="message">${escapeHtml(message)}</p>`;
		}
	};

	try {
		if (!state.scheduleTemplateHtml) {
			const response = await fetch("./schedule.html", { cache: "no-store" });
			if (!response.ok) {
				throw new Error(`스케줄 화면을 불러오지 못했습니다. (${response.status})`);
			}
			state.scheduleTemplateHtml = await response.text();
		}

		const useCache = !refresh && Boolean(state.scheduleCacheYear) && state.scheduleCacheYear === state.scheduleYear;
		if (!useCache) {
			if (!state.scheduleYears.length) {
				await loadScheduleYears();
			}
			if (!state.scheduleYear || !state.scheduleYears.includes(state.scheduleYear)) {
				state.scheduleYear = state.scheduleYears[0] || "";
			}

			const months = state.scheduleYear ? await loadScheduleMonths(state.scheduleYear) : [];
			if (isStale()) {
				return;
			}
			state.scheduleBusy = false;
			state.scheduleMonths = months;
			state.scheduleRecordsByMonth = {};
			const initialMonth = getInitialScheduleMonth(months);
			const initialIndex = months.indexOf(initialMonth);
			state.scheduleLoadedStart = initialIndex;
			state.scheduleLoadedEnd = initialIndex;
			state.undecidedRecords = await loadUndecidedScheduleRecords();
			if (initialIndex >= 0) {
				state.scheduleRecordsByMonth[initialMonth] = await loadScheduleMonthRecords(state.scheduleYear, initialMonth);
			}
			if (isStale()) {
				return;
			}
			state.scheduleCacheYear = state.scheduleYear;
		}

		let section = app.querySelector(".app-schedule");
		if (!section) {
			return;
		}
		if (!section.querySelector(".schedule-table")) {
			section.outerHTML = state.scheduleTemplateHtml;
			section = app.querySelector(".app-schedule");
		}
		if (!section) {
			return;
		}
		const yearSelect = app.querySelector(".year-select");
		if (yearSelect) {
			yearSelect.innerHTML = buildYearOptionsHtml();
		}
		section.onscroll = () => {
			const nearBottom = section.scrollTop + section.clientHeight >= section.scrollHeight - 40;
			const nearTop = section.scrollTop <= 40;
			if (nearBottom) {
				extendScheduleMonths(1);
			} else if (nearTop) {
				extendScheduleMonths(-1);
			}
		};
		renderLoadedScheduleRows(!useCache);
	} catch (error) {
		if (!isStale()) {
			showMessage(error.message || "스케줄 데이터 로딩 중 오류가 발생했습니다.");
		}
	}
}

function parseDateString(dateString) {
	const [year, month, day] = dateString.split("-").map(Number);
	return new Date(year, month - 1, day);
}

function shiftDateString(dateString, days) {
	const date = parseDateString(dateString);
	date.setDate(date.getDate() + days);
	return formatDateString(date);
}

function getSummaryRange() {
	const { mode, date, startDate, endDate } = state.summary;
	if (mode === "range") {
		return { start: startDate, end: endDate, label: `${startDate} ~ ${endDate}` };
	}
	const base = parseDateString(date);
	if (mode === "week") {
		const start = shiftDateString(date, -((base.getDay() + 6) % 7));
		const end = shiftDateString(start, 5);
		return { start, end, label: `${start} ~ ${end}` };
	}
	if (mode === "month") {
		const year = base.getFullYear();
		const month = base.getMonth();
		return {
			start: formatDateString(new Date(year, month, 1)),
			end: formatDateString(new Date(year, month + 1, 0)),
			label: `${year}-${String(month + 1).padStart(2, "0")}`
		};
	}
	return { start: `${base.getFullYear()}-01-01`, end: `${base.getFullYear()}-12-31`, label: `${base.getFullYear()}년` };
}

function shiftSummaryDate(delta) {
	const { mode, date } = state.summary;
	const base = parseDateString(date);
	if (mode === "week") {
		state.summary.date = shiftDateString(date, delta * 7);
	} else if (mode === "month") {
		state.summary.date = formatDateString(new Date(base.getFullYear(), base.getMonth() + delta, 1));
	} else if (mode === "year") {
		state.summary.date = formatDateString(new Date(base.getFullYear() + delta, 0, 1));
	}
}

async function loadSummaryRecords(startDate, endDate) {
	const monthCursor = parseDateString(startDate);
	monthCursor.setDate(1);
	const lastDate = parseDateString(endDate);
	const requests = [];
	while (monthCursor <= lastDate) {
		const year = String(monthCursor.getFullYear());
		const month = String(monthCursor.getMonth() + 1).padStart(2, "0");
		requests.push(loadScheduleMonthRecords(year, month));
		monthCursor.setMonth(monthCursor.getMonth() + 1);
	}
	const records = (await Promise.all(requests)).flat();
	return records
		.filter((record) => {
			const date = getScheduleRecordDate(record);
			return date >= startDate && date <= endDate;
		})
		.sort(
			(a, b) =>
				getScheduleRecordDate(a).localeCompare(getScheduleRecordDate(b)) ||
				String(a.consignee ?? "").localeCompare(String(b.consignee ?? ""), "ko")
		);
}

function groupRecordsByDate(records) {
	const groups = new Map();
	records.forEach((record) => {
		const date = getScheduleRecordDate(record);
		groups.set(date, [...(groups.get(date) ?? []), record]);
	});
	return groups;
}

function isBlankOrZero(value) {
	const text = String(value ?? "").trim();
	return text === "" || text === "0";
}

function hasNonZeroContainer(record) {
	return !isBlankOrZero(record.container20) || !isBlankOrZero(record.container40);
}

function getSummarySpec(record) {
	if (String(record.container20 ?? "").trim() === "0" && String(record.container40 ?? "").trim() === "0" && isBlankOrZero(record.spec)) {
		return `${record.Pqty ?? ""}P(${record.incargo ?? ""}EA)`;
	}
	return record.spec ?? "";
}

function buildSummarySpecCounts(members) {
	const counts = { "40": 0, "20": 0, L: 0 };
	const units = new Map();
	members.forEach((record, index) => {
		const container = String(record.container ?? "").trim();
		const key = container || `row-${index}`;
		units.set(key, [...(units.get(key) ?? []), record]);
	});
	[...units.values()].forEach((rows) => {
		const record = rows.find(hasNonZeroContainer) ?? rows[0];
		const spec = String(getSummarySpec(record)).toUpperCase();
		const head = spec.slice(0, 2);
		if (head.includes("40")) {
			counts["40"] += 1;
		}
		if (head.includes("20")) {
			counts["20"] += 1;
		}
		if (/LCL|(?:^|[^A-Z])L(?:[^A-Z]|$)/.test(spec)) {
			counts.L += 1;
		}
	});
	return Object.keys(counts)
		.filter((key) => counts[key] > 0)
		.map((key) => `${key}*${counts[key]}`)
		.join(",");
}

function buildSummaryTableHtml(records, showDate = true) {
	if (!records.length) {
		return `<p class="message">데이터가 없습니다.</p>`;
	}
	const groups = new Map();
	records.forEach((record, index) => {
		const container = String(record.container ?? "").trim();
		const key = container ? `${getScheduleRecordDate(record)}|${container}` : `row-${index}`;
		groups.set(key, [...(groups.get(key) ?? []), record]);
	});
	const rows = [...groups.values()]
		.map((members, groupIndex) => {
			const groupId = `g${groupIndex}`;
			const groupSpec =
				members.length > 1
					? getSummarySpec(members.find(hasNonZeroContainer) ?? members[0])
					: getSummarySpec(members[0]);
			return members
				.map((record, memberIndex) => {
					const isSub = memberIndex > 0;
					const toggleHtml =
						memberIndex === 0 && members.length > 1
							? `<button type="button" class="summary-toggle" data-summary-toggle="${groupId}" aria-expanded="false" title="같은 컨테이너 ${members.length}건">+</button>`
							: "";
					return `<tr class="${isSub ? "summary-sub-row" : ""}" data-summary-group="${groupId}">
				${showDate ? `<td>${toggleHtml}${escapeHtml(getScheduleRecordDate(record))}</td>` : ""}
				<td>${showDate ? "" : toggleHtml}${escapeHtml(record.consignee ?? "")}</td>
				<td>${escapeHtml(record.description ?? "")}</td>
				<td>${escapeHtml(members.length > 1 ? groupSpec : getSummarySpec(record))}</td>
			</tr>`;
				})
				.join("");
		})
		.join("");
	const dailyGroups = new Map();
	records.forEach((record) => {
		const date = getScheduleRecordDate(record);
		const consignee = String(record.consignee ?? "").trim();
		if (!dailyGroups.has(date)) {
			dailyGroups.set(date, new Map());
		}
		const consignees = dailyGroups.get(date);
		consignees.set(consignee, [...(consignees.get(consignee) ?? []), record]);
	});
	const dailyItemsHtml = [...dailyGroups.entries()]
		.sort(([a], [b]) => a.localeCompare(b))
		.flatMap(([, consignees]) =>
			[...consignees.entries()].map(
				([consignee, members]) =>
					`<span class="summary-tab-item">${escapeHtml(consignee)} ${escapeHtml(buildSummarySpecCounts(members))}</span>`
			)
		)
		.join("");
	return `<div class="table-wrap summary-table-wrap"><div class="summary-table-area"><table class="summary-table">
		<thead><tr>${showDate ? "<th>날짜</th>" : ""}<th>화주</th><th>품명</th><th>Spec</th></tr></thead>
		<tbody>${rows}</tbody>
	</table></div><div class="summary-tab">${dailyItemsHtml}</div></div>`;
}

function buildSummaryWeekHtml(records, startDate, undecidedRecords = []) {
	const recordsByDate = groupRecordsByDate(records);
	const cards = Array.from({ length: 6 }, (_, index) => {
		const date = shiftDateString(startDate, index);
		const weekday = SUMMARY_WEEKDAY_LABELS[parseDateString(date).getDay()];
		const isUndecidedCard = index === 5;
		const headLabel = isUndecidedCard ? UNDECIDED_DATE : `${date} (${weekday})`;
		const cardRecords = isUndecidedCard
			? [...(recordsByDate.get(date) ?? []), ...undecidedRecords]
			: recordsByDate.get(date) ?? [];
		return `<section class="summary-day-card">
			<header class="summary-day-head">${headLabel}</header>
			${buildSummaryTableHtml(cardRecords, false)}
		</section>`;
	});
	return `<div class="summary-week-grid">${cards.join("")}</div>`;
}

function buildSummaryCalendarHtml(records, startDate) {
	const recordsByDate = groupRecordsByDate(records);
	const first = parseDateString(startDate);
	const year = first.getFullYear();
	const month = first.getMonth();
	const daysInMonth = new Date(year, month + 1, 0).getDate();
	const cells = Array.from({ length: first.getDay() }, () => `<td class="summary-cal-empty"></td>`);
	for (let day = 1; day <= daysInMonth; day += 1) {
		const date = formatDateString(new Date(year, month, day));
		const items = (recordsByDate.get(date) ?? [])
			.map(
				(record) =>
					`<div class="summary-cal-item">${escapeHtml(record.consignee ?? "")} · ${escapeHtml(record.description ?? "")}</div>`
			)
			.join("");
		cells.push(`<td><div class="summary-cal-date">${day}</div>${items}</td>`);
	}
	while (cells.length % 7) {
		cells.push(`<td class="summary-cal-empty"></td>`);
	}
	const rows = [];
	for (let index = 0; index < cells.length; index += 7) {
		rows.push(`<tr>${cells.slice(index, index + 7).join("")}</tr>`);
	}
	const headHtml = SUMMARY_WEEKDAY_LABELS.map((label) => `<th>${label}</th>`).join("");
	return `<div class="table-wrap"><table class="summary-calendar">
		<thead><tr>${headHtml}</tr></thead>
		<tbody>${rows.join("")}</tbody>
	</table></div>`;
}

function buildSummaryFilterHtml(range) {
	const { mode, date, startDate, endDate } = state.summary;
	const modeButtonsHtml = Object.entries(SUMMARY_MODE_LABELS)
		.map(
			([id, label]) =>
				`<button type="button" class="${mode === id ? "active" : ""}" data-summary-mode="${id}">${label}</button>`
		)
		.join("");
	const controlsHtml = mode === "range"
		? `<input type="date" class="summary-date" data-summary-field="startDate" value="${startDate}" aria-label="검색 시작일">
			~ <input type="date" class="summary-date" data-summary-field="endDate" value="${endDate}" aria-label="검색 종료일">`
		: `<button type="button" data-summary-nav="-1" aria-label="이전">◀</button>
			<input type="date" class="summary-date" data-summary-field="date" value="${date}" aria-label="기준일">
			<button type="button" data-summary-nav="1" aria-label="다음">▶</button>`;
	return `<div class="summary-filter">${modeButtonsHtml}${controlsHtml}<span class="summary-filter-label">${range.label}</span></div>`;
}

function renderSummarySection(bodyHtml) {
	const section = app.querySelector(".app-summary");
	if (!section) {
		return;
	}
	section.innerHTML = `${buildSummaryFilterHtml(getSummaryRange())}<div class="summary-body">${bodyHtml}</div>`;
	section.onclick = handleSummaryClick;
	section.onchange = handleSummaryChange;
}

function handleSummaryClick(event) {
	const toggleButton = event.target.closest("[data-summary-toggle]");
	if (toggleButton) {
		const isOpen = toggleButton.classList.toggle("open");
		toggleButton.textContent = isOpen ? "-" : "+";
		toggleButton.setAttribute("aria-expanded", String(isOpen));
		event.currentTarget
			.querySelectorAll(`tr.summary-sub-row[data-summary-group="${toggleButton.dataset.summaryToggle}"]`)
			.forEach((row) => row.classList.toggle("open", isOpen));
		return;
	}
	const modeButton = event.target.closest("[data-summary-mode]");
	if (modeButton) {
		state.summary.mode = modeButton.dataset.summaryMode;
		loadSummaryView();
		return;
	}
	const navButton = event.target.closest("[data-summary-nav]");
	if (navButton) {
		shiftSummaryDate(Number(navButton.dataset.summaryNav));
		loadSummaryView();
		return;
	}
}

function handleSummaryChange(event) {
	const field = event.target.dataset.summaryField;
	if (!field || !event.target.value) {
		return;
	}
	state.summary[field] = event.target.value;
	if (field === "date") {
		loadSummaryView();
		return;
	}
	if (state.summary.startDate && state.summary.endDate) {
		if (state.summary.startDate > state.summary.endDate) {
			window.alert("시작일이 종료일보다 늦을 수 없습니다.");
		} else {
			loadSummaryView();
		}
	}
}

function openSummaryTab() {
	if (!state.summaryTabOpen) {
		const today = getTodayDateString();
		state.summary = { ...state.summary, mode: "week", date: today, startDate: today, endDate: today };
	}
	state.summaryTabOpen = true;
	state.activeView = "summary";
	renderTable();
}

async function loadSummaryView() {
	const requestId = ++state.summary.requestId;
	const range = getSummaryRange();
	renderSummarySection(`<p class="message">불러오는 중...</p>`);
	try {
		const records = await loadSummaryRecords(range.start, range.end);
		if (requestId !== state.summary.requestId) {
			return;
		}
		const { mode } = state.summary;
		let bodyHtml;
		if (mode === "week") {
			const undecidedRecords = await loadUndecidedScheduleRecords();
			if (requestId !== state.summary.requestId) {
				return;
			}
			bodyHtml = buildSummaryWeekHtml(records, range.start, undecidedRecords);
		} else if (mode === "month") {
			bodyHtml = buildSummaryCalendarHtml(records, range.start);
		} else {
			bodyHtml = buildSummaryTableHtml(records);
		}
		renderSummarySection(bodyHtml);
	} catch (error) {
		if (requestId === state.summary.requestId) {
			renderSummarySection(`<p class="message">${escapeHtml(error.message || "요약 데이터 로딩 중 오류가 발생했습니다.")}</p>`);
		}
	}
}

const REPORT_PX_TO_PT = 0.75;
// A4 landscape width (297mm = 841.89pt) minus 0.5in left and right page margins.
const A4_LANDSCAPE_PRINT_WIDTH_PT = 841.89 - 72;

function getReportNodeText(node) {
	if (node.nodeType === Node.TEXT_NODE) {
		return node.textContent;
	}
	if (node.nodeType !== Node.ELEMENT_NODE || node.hidden || node.tagName === "BUTTON") {
		return "";
	}
	if (node.tagName === "INPUT") {
		return node.value ?? "";
	}
	if (node.tagName === "SELECT") {
		return node.selectedOptions[0]?.textContent ?? "";
	}
	return Array.from(node.childNodes).map(getReportNodeText).join("");
}

const REPORT_XLSX_FOOTER_LOGO_HEIGHT_PT = 56.7;

function getReportColumnName(index) {
	let name = "";
	for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) {
		name = String.fromCharCode(65 + ((n - 1) % 26)) + name;
	}
	return name;
}

function buildReportSheetXml(tables, logo) {
	const placed = [];
	const rowHeights = new Map();
	let rowOffset = 0;

	tables.forEach(({ title, table }) => {
		if (title) {
			placed.push({ r: rowOffset, c: 0, uc: 0, ucSpan: 1, cell: null, text: title, colSpan: 1, rowSpan: 1 });
			rowOffset++;
		}
		const rows = Array.from(table.rows).filter((row) => !row.hidden);
		const occupied = new Set();
		const meta = { tStart: rowOffset, tEnd: rowOffset + rows.length - 1, hEnd: -1, cols: 0, title, wide: REPORT_XLSX_WIDE_COLUMNS[title] ?? [] };
		rows.forEach((row, localR) => {
			const r = rowOffset + localR;
			let c = 0;
			Array.from(row.cells).forEach((cell) => {
				while (occupied.has(`${localR},${c}`)) {
					c++;
				}
				const colSpan = cell.colSpan || 1;
				const rowSpan = cell.rowSpan || 1;
				for (let dr = 0; dr < rowSpan; dr++) {
					for (let dc = 0; dc < colSpan; dc++) {
						occupied.add(`${localR + dr},${c + dc}`);
					}
				}
				if (cell.tagName === "TH") {
					meta.hEnd = Math.max(meta.hEnd, r);
				}
				const uc = reportUnitIndex(meta, c);
				const ucEnd = reportUnitIndex(meta, c + colSpan);
				placed.push({ r, c, uc, ucSpan: ucEnd - uc, cell, text: null, colSpan, rowSpan, table: meta });
				meta.cols = Math.max(meta.cols, ucEnd);
				c += colSpan;
			});
			rowHeights.set(r, row.getBoundingClientRect().height);
		});
		rowOffset += rows.length + 1;
	});

	const totalRows = Math.max(0, rowOffset - 1);
	const colCount = Math.max(0, ...placed.map((item) => item.uc + item.ucSpan));
	// Excel column width is in characters (Calibri 11: 7px per char + 5px padding); convert from the A4 point width.
	const columnWidthPt = colCount ? A4_LANDSCAPE_PRINT_WIDTH_PT / colCount : 48;
	const columnWidthChars = ((columnWidthPt / REPORT_PX_TO_PT) - 5) / 7;
	const colsXml = Array.from({ length: colCount }, (_, index) => {
		return `<col min="${index + 1}" max="${index + 1}" width="${columnWidthChars.toFixed(2)}" customWidth="1"/>`;
	}).join("");
	const styles = createReportStyleRegistry();
	const owner = new Map();
	placed.forEach((item) => {
		if (!item.cell) {
			return;
		}
		for (let dr = 0; dr < item.rowSpan; dr++) {
			for (let dc = 0; dc < item.ucSpan; dc++) {
				owner.set(`${item.r + dr},${item.uc + dc}`, item);
			}
		}
	});
	const sameCell = (r, c, item) => owner.get(`${r},${c}`) === item;
	const cellXml = (r, c, styleKey, value, sides) => {
		const s = styles.xfId(styleKey, sides);
		const ref = `${getReportColumnName(c)}${r + 1}`;
		return value
			? `<c r="${ref}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${escapeHtml(value)}</t></is></c>`
			: `<c r="${ref}" s="${s}"/>`;
	};
	const cellsByRow = Array.from({ length: totalRows }, () => []);
	placed.forEach((item) => {
		if (!item.cell) {
			cellsByRow[item.r].push({ c: item.uc, xml: cellXml(item.r, item.uc, "cell-title", item.text, ["", "", "", ""]) });
		}
	});
	owner.forEach((item, key) => {
		const [r, c] = key.split(",").map(Number);
		if (r >= totalRows) {
			return;
		}
		const text = getReportNodeText(item.cell).replace(/\s+/g, " ").trim();
		const isHead = item.cell.tagName === "TH";
		const isTotal = item.cell.parentElement?.classList.contains("total");
		const isSmallHead = isHead && item.table.title === "Detail_BL" && REPORT_XLSX_SMALL_HEAD_TEXT.test(text.replace(/\s/g, ""));
		const styleKey = isSmallHead ? "cell-head-small" : isHead ? "cell-head" : isTotal ? "cell-total" : item.cell.classList.contains("left") ? "cell-left" : "cell-center";
		const value = r === item.r && c === item.uc ? text : "";
		const sides = [
			sameCell(r, c - 1, item) ? "" : vEdgeStyle(item.table, c),
			sameCell(r, c + 1, item) ? "" : vEdgeStyle(item.table, c + 1),
			sameCell(r - 1, c, item) ? "" : hEdgeStyle(item.table, r),
			sameCell(r + 1, c, item) ? "" : hEdgeStyle(item.table, r + 1)
		];
		cellsByRow[r].push({ c, xml: cellXml(r, c, styleKey, value, sides) });
	});
	const rowsXml = cellsByRow.map((cells, r) => {
		const cellsXml = cells.sort((a, b) => a.c - b.c).map((entry) => entry.xml).join("");
		const heightPt = (rowHeights.get(r) ?? 20) * REPORT_PX_TO_PT;
		return `<row r="${r + 1}" ht="${heightPt.toFixed(2)}" customHeight="1">${cellsXml}</row>`;
	}).join("");
	const mergesXml = placed
		.filter((item) => item.cell && (item.ucSpan > 1 || item.rowSpan > 1))
		.map(({ r, uc, ucSpan, rowSpan }) => `<mergeCell ref="${getReportColumnName(uc)}${r + 1}:${getReportColumnName(uc + ucSpan - 1)}${r + rowSpan}"/>`)
		.join("");
	const lastColumn = getReportColumnName(Math.max(colCount, 1) - 1);
	const sheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
<dimension ref="A1:${lastColumn}${Math.max(totalRows, 1)}"/>
<sheetViews><sheetView workbookViewId="0"/></sheetViews>
<sheetFormatPr defaultRowHeight="15"/>
<cols>${colsXml}</cols>
<sheetData>${rowsXml}</sheetData>
${mergesXml ? `<mergeCells count="${placed.filter((item) => item.cell && (item.ucSpan > 1 || item.rowSpan > 1)).length}">${mergesXml}</mergeCells>` : ""}
<pageMargins left="0.5" right="0.5" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>
${logo ? `<drawing r:id="rId1"/>` : ""}
</worksheet>`;
	return { sheetXml, drawingXml: logo ? buildReportLogoDrawing(logo, colCount, columnWidthPt, totalRows) : null, stylesXml: styles.xml() };
}

async function loadReportFooterLogo() {
	try {
		const response = await fetch("./fineLogo.png");
		if (!response.ok) {
			return null;
		}
		const data = new Uint8Array(await response.arrayBuffer());
		const view = new DataView(data.buffer);
		return { data, width: view.getUint32(16), height: view.getUint32(20) };
	} catch {
		return null;
	}
}

// Anchors the logo in a cell-free area below the last row, right-aligned to the table's right edge.
function buildReportLogoDrawing(logo, colCount, columnWidthPt, totalRows) {
	const EMU_PER_PT = 12700;
	const heightEmu = Math.round(REPORT_XLSX_FOOTER_LOGO_HEIGHT_PT * EMU_PER_PT);
	const widthEmu = Math.round(heightEmu * logo.width / logo.height);
	const tableWidthEmu = colCount * columnWidthPt * EMU_PER_PT;
	const startEmu = Math.max(0, tableWidthEmu - widthEmu);
	const colIndex = Math.floor(startEmu / (columnWidthPt * EMU_PER_PT));
	const colOffEmu = Math.round(startEmu - colIndex * columnWidthPt * EMU_PER_PT);
	const rowIndex = totalRows + 1;
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<xdr:oneCellAnchor><xdr:from><xdr:col>${colIndex}</xdr:col><xdr:colOff>${colOffEmu}</xdr:colOff><xdr:row>${rowIndex}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="${widthEmu}" cy="${heightEmu}"/>
<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="fineLogo"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>
<xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${widthEmu}" cy="${heightEmu}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>
</xdr:wsDr>`;
}

const REPORT_XLSX_CELL_FORMATS = {
	"cell-title": { fontId: 1, fillId: 0, horizontal: "left", wrap: false },
	"cell-center": { fontId: 0, fillId: 0, horizontal: "center", wrap: true },
	"cell-left": { fontId: 0, fillId: 0, horizontal: "left", wrap: true },
	"cell-head": { fontId: 1, fillId: 2, horizontal: "center", wrap: true },
	"cell-head-small": { fontId: 2, fillId: 2, horizontal: "center", wrap: true },
	"cell-total": { fontId: 1, fillId: 0, horizontal: "center", wrap: true }
};

// Logical column indexes (per table title) that take two Excel grid units, i.e. twice the normal width.
const REPORT_XLSX_WIDE_COLUMNS = { Detail_BL: [0], Detail_Container: [0, 1] };
const REPORT_XLSX_SMALL_HEAD_TEXT = /^(과부족수량|실입고수량)$/;

function reportUnitIndex(meta, logicalColumn) {
	return logicalColumn + meta.wide.filter((index) => index < logicalColumn).length;
}

// Table outer sides are medium, header bottom and table bottom are double, inner lines are thin.
function hEdgeStyle(meta, y) {
	if (y === meta.tStart) {
		return "medium";
	}
	if (y === meta.tEnd + 1 || (meta.hEnd >= 0 && y === meta.hEnd + 1)) {
		return "double";
	}
	return "thin";
}

function vEdgeStyle(meta, x) {
	return x === 0 || x === meta.cols ? "medium" : "thin";
}

function createReportStyleRegistry() {
	const borders = ["<border><left/><right/><top/><bottom/><diagonal/></border>"];
	const borderIds = new Map();
	const xfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
	const xfIds = new Map();
	const sideXml = (tag, style) => (style ? `<${tag} style="${style}"><color rgb="FF000000"/></${tag}>` : `<${tag}/>`);
	return {
		xfId(styleKey, sides) {
			const key = `${styleKey}|${sides.join("|")}`;
			if (xfIds.has(key)) {
				return xfIds.get(key);
			}
			const format = REPORT_XLSX_CELL_FORMATS[styleKey];
			let borderId = 0;
			if (sides.some(Boolean)) {
				const borderKey = sides.join("|");
				if (!borderIds.has(borderKey)) {
					const [l, r, t, b] = sides;
					borders.push(`<border>${sideXml("left", l)}${sideXml("right", r)}${sideXml("top", t)}${sideXml("bottom", b)}<diagonal/></border>`);
					borderIds.set(borderKey, borders.length - 1);
				}
				borderId = borderIds.get(borderKey);
			}
			const alignment = format.wrap
				? `<alignment horizontal="${format.horizontal}" vertical="center" wrapText="1"/>`
				: `<alignment horizontal="${format.horizontal}" vertical="center"/>`;
			xfs.push(`<xf numFmtId="0" fontId="${format.fontId}" fillId="${format.fillId}" borderId="${borderId}" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">${alignment}</xf>`);
			xfIds.set(key, xfs.length - 1);
			return xfs.length - 1;
		},
		xml() {
			return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="7.7"/><name val="Calibri"/></font></fonts>
<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="${borders.length}">${borders.join("")}</borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="${xfs.length}">${xfs.join("")}</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`;
		}
	};
}

const REPORT_CRC32_TABLE = Array.from({ length: 256 }, (_, n) => {
	let c = n;
	for (let k = 0; k < 8; k++) {
		c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
	}
	return c >>> 0;
});

function calcReportCrc32(data) {
	let crc = 0xffffffff;
	for (const byte of data) {
		crc = REPORT_CRC32_TABLE[(crc ^ byte) & 0xff] ^ (crc >>> 8);
	}
	return (crc ^ 0xffffffff) >>> 0;
}

// Builds an uncompressed (stored) zip package, which is a valid xlsx container.
function buildReportZip(files) {
	const encoder = new TextEncoder();
	const chunks = [];
	const centralChunks = [];
	let offset = 0;
	files.forEach(({ name, data }) => {
		const nameBytes = encoder.encode(name);
		const crc = calcReportCrc32(data);
		const local = new DataView(new ArrayBuffer(30));
		local.setUint32(0, 0x04034b50, true);
		local.setUint16(4, 20, true);
		local.setUint16(12, 0x21, true);
		local.setUint32(14, crc, true);
		local.setUint32(18, data.length, true);
		local.setUint32(22, data.length, true);
		local.setUint16(26, nameBytes.length, true);
		chunks.push(new Uint8Array(local.buffer), nameBytes, data);

		const central = new DataView(new ArrayBuffer(46));
		central.setUint32(0, 0x02014b50, true);
		central.setUint16(4, 20, true);
		central.setUint16(6, 20, true);
		central.setUint16(14, 0x21, true);
		central.setUint32(16, crc, true);
		central.setUint32(20, data.length, true);
		central.setUint32(24, data.length, true);
		central.setUint16(28, nameBytes.length, true);
		central.setUint32(42, offset, true);
		centralChunks.push(new Uint8Array(central.buffer), nameBytes);
		offset += 30 + nameBytes.length + data.length;
	});
	const centralSize = centralChunks.reduce((sum, part) => sum + part.length, 0);
	const end = new DataView(new ArrayBuffer(22));
	end.setUint32(0, 0x06054b50, true);
	end.setUint16(8, files.length, true);
	end.setUint16(10, files.length, true);
	end.setUint32(12, centralSize, true);
	end.setUint32(16, offset, true);
	return new Blob([...chunks, ...centralChunks, new Uint8Array(end.buffer)], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}

const REPORT_XLSX_INCLUDE_LOGO = true;

async function saveReportAsExcel(doc) {
	const logo = REPORT_XLSX_INCLUDE_LOGO ? await loadReportFooterLogo() : null;
	const tables = Array.from(doc.querySelectorAll("table")).map((table) => ({
		title: table.previousElementSibling?.textContent.trim() || "",
		table
	}));
	const { sheetXml, drawingXml, stylesXml } = buildReportSheetXml(tables, logo);
	const encoder = new TextEncoder();
	const xmlHeader = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n`;
	const files = [
		{
			name: "[Content_Types].xml",
			data: encoder.encode(`${xmlHeader}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${logo ? `<Default Extension="png" ContentType="image/png"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>` : ""}<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`)
		},
		{
			name: "_rels/.rels",
			data: encoder.encode(`${xmlHeader}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`)
		},
		{
			name: "xl/workbook.xml",
			data: encoder.encode(`${xmlHeader}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Report" sheetId="1" r:id="rId1"/></sheets></workbook>`)
		},
		{
			name: "xl/_rels/workbook.xml.rels",
			data: encoder.encode(`${xmlHeader}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`)
		},
		{ name: "xl/styles.xml", data: encoder.encode(stylesXml) },
		{ name: "xl/worksheets/sheet1.xml", data: encoder.encode(sheetXml) }
	];
	if (logo) {
		files.push(
			{
				name: "xl/worksheets/_rels/sheet1.xml.rels",
				data: encoder.encode(`${xmlHeader}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>`)
			},
			{ name: "xl/drawings/drawing1.xml", data: encoder.encode(drawingXml) },
			{
				name: "xl/drawings/_rels/drawing1.xml.rels",
				data: encoder.encode(`${xmlHeader}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/></Relationships>`)
			},
			{ name: "xl/media/image1.png", data: logo.data }
		);
	}

	const blob = buildReportZip(files);
	const url = URL.createObjectURL(blob);
	const link = document.createElement("a");
	link.href = url;
	link.download = `${doc.title || "report"}.xlsx`;
	document.body.append(link);
	link.click();
	link.remove();
	URL.revokeObjectURL(url);
}

function createReportTab(records) {
	const id = `report-${Date.now()}`;
	const firstBl = String(records[0]?.bl ?? "").trim() || "BL";
	const label = records.length > 1 ? `${firstBl} 외 ${records.length - 1}건` : firstBl;
	state.reportTabs = [...state.reportTabs, { id, label, records }];
	saveReportTabs();
	state.activeView = `report:${id}`;
	renderTable();
}

function closeReportTab(id) {
	state.reportTabs = state.reportTabs.filter((tab) => tab.id !== id);
	saveReportTabs();
	if (state.activeView === `report:${id}`) {
		state.activeView = "schedule";
	}
	renderTable();
}

function renderMessage(message) {
	if (!app) {
		return;
	}
	app.innerHTML = `<section class="table-section"><p class="message">${message}</p></section>`;
}

async function loadWorkbook() {
	try {
		await initFirebaseDatabase();
	} catch (error) {
		renderMessage(error.message || "Firebase 초기화 중 오류가 발생했습니다.");
		return;
	}

	try {
		await loadSheetNamesFromDatabase();
		state.activeSheetName = state.sheetNames[0] || "";
		await loadSheetRowsFromDatabase(state.activeSheetName);
	} catch (error) {
		state.sheetLoadError = error.message || "Firebase 데이터 로딩 중 오류가 발생했습니다.";
	}

	renderTable();
}

if (app) {
	loadWorkbook();
}
