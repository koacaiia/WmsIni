const { onRequest } = require("firebase-functions/v2/https");
const admin = require("firebase-admin");

admin.initializeApp();

const UNIPASS_CARGO_TRACKING_URL =
	"https://unipass.customs.go.kr:38010/ext/rest/cargCsclPrgsInfoQry/retrieveCargCsclPrgsInfo";
const UNIPASS_CONTAINER_URL =
	"https://unipass.customs.go.kr:38010/ext/rest/cntrQryBrkdQry/retrieveCntrQryBrkd";

const ALLOWED_ORIGINS = new Set([
	"http://127.0.0.1:5500",
	"http://localhost:5500",
	"https://koacaiia.github.io"
]);

// Worst case is about 3 x 5s + short gaps, so the client waits up to 20s.
const UNIPASS_MAX_ATTEMPTS = 3;
const UNIPASS_REQUEST_TIMEOUT_MS = 5000;
const UNIPASS_RETRY_DELAY_MS = 300;

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

const fetchUnipass = async (url) => {
	let lastError;
	for (let attempt = 1; attempt <= UNIPASS_MAX_ATTEMPTS; attempt += 1) {
		try {
			return await fetch(url, { signal: AbortSignal.timeout(UNIPASS_REQUEST_TIMEOUT_MS) });
		} catch (error) {
			lastError = error;
			console.warn(`UNIPASS request attempt ${attempt} failed`, error.cause?.code ?? error.name ?? error.message);
			if (attempt < UNIPASS_MAX_ATTEMPTS) {
				await sleep(UNIPASS_RETRY_DELAY_MS);
			}
		}
	}
	throw lastError;
};

const describeUpstreamError = (error) => error.cause?.code ?? error.name ?? "UNKNOWN";

const applyCors = (req, res) => {
	const origin = req.get("origin");
	if (origin && ALLOWED_ORIGINS.has(origin)) {
		res.set("Access-Control-Allow-Origin", origin);
		res.set("Vary", "Origin");
	}
};

exports.containerInfo = onRequest({ region: "asia-northeast3", cors: false }, async (req, res) => {
	applyCors(req, res);
	if (req.method === "OPTIONS") {
		res.set("Access-Control-Allow-Methods", "GET");
		res.status(204).send("");
		return;
	}
	if (req.method !== "GET") {
		res.status(405).send("Method Not Allowed");
		return;
	}

	const cargMtNo = String(req.query.cargMtNo ?? "").trim();
	if (!cargMtNo) {
		res.status(400).send("cargMtNo is required");
		return;
	}

	try {
		const snapshot = await admin.database().ref("reference/apiKeys/contNo").get();
		const apiKey = String(snapshot.val() ?? "").trim();
		if (!apiKey) {
			res.status(500).send("contNo API key is not configured");
			return;
		}
		const url = `${UNIPASS_CONTAINER_URL}?crkyCn=${encodeURIComponent(apiKey)}&cargMtNo=${encodeURIComponent(cargMtNo)}`;
		const upstream = await fetchUnipass(url);
		res.status(upstream.status).type("application/xml").send(await upstream.text());
	} catch (error) {
		console.error("containerInfo proxy failed", error);
		res.status(502).send(`UNIPASS request failed: ${describeUpstreamError(error)}`);
	}
});

const fetchContainerXmlBestEffort = async (cargMtNo) => {
	try {
		const snapshot = await admin.database().ref("reference/apiKeys/contNo").get();
		const apiKey = String(snapshot.val() ?? "").trim();
		if (!apiKey) {
			return "";
		}
		const url = `${UNIPASS_CONTAINER_URL}?crkyCn=${encodeURIComponent(apiKey)}&cargMtNo=${encodeURIComponent(cargMtNo)}`;
		const upstream = await fetch(url, { signal: AbortSignal.timeout(10000) });
		return upstream.ok ? await upstream.text() : "";
	} catch (error) {
		console.error("container lookup inside cargoTracking failed", describeUpstreamError(error));
		return "";
	}
};

exports.cargoTracking = onRequest({ region: "asia-northeast3", cors: false }, async (req, res) => {
	applyCors(req, res);
	if (req.method === "OPTIONS") {
		res.set("Access-Control-Allow-Methods", "GET");
		res.status(204).send("");
		return;
	}
	if (req.method !== "GET") {
		res.status(405).send("Method Not Allowed");
		return;
	}

	const blNo = String(req.query.blNo ?? "").trim();
	const blYy = String(req.query.blYy ?? new Date().getFullYear()).trim();
	if (!blNo) {
		res.status(400).send("blNo is required");
		return;
	}

	try {
		const snapshot = await admin.database().ref("reference/apiKeys/cargoTracking").get();
		const apiKey = String(snapshot.val() ?? "").trim();
		if (!apiKey) {
			res.status(500).send("cargoTracking API key is not configured");
			return;
		}

		const queryUnipass = async (param) => {
			const url = `${UNIPASS_CARGO_TRACKING_URL}?crkyCn=${encodeURIComponent(apiKey)}&blYy=${encodeURIComponent(blYy)}&${param}=${encodeURIComponent(blNo)}`;
			const upstream = await fetchUnipass(url);
			return { status: upstream.status, xml: await upstream.text() };
		};
		const hasNoResult = (xml) => /<tCnt>-1<\/tCnt>|<tCnt>0<\/tCnt>/.test(xml);

		let result = await queryUnipass("mblNo");
		if (result.status !== 200 || hasNoResult(result.xml)) {
			result = await queryUnipass("hblNo");
		}
		if (result.status === 200 && !hasNoResult(result.xml)) {
			const cargMtNo = result.xml.match(/<cargMtNo>([^<]+)<\/cargMtNo>/)?.[1]?.trim();
			const containerXml = cargMtNo ? await fetchContainerXmlBestEffort(cargMtNo) : "";
			const lastCloseTag = result.xml.lastIndexOf("</");
			if (containerXml && lastCloseTag !== -1) {
				const block = `<containerInfoXml><![CDATA[${containerXml}]]></containerInfoXml>`;
				result.xml = result.xml.slice(0, lastCloseTag) + block + result.xml.slice(lastCloseTag);
			}
		}
		res.status(result.status).type("application/xml").send(result.xml);
	} catch (error) {
		console.error("cargoTracking proxy failed", error);
		res.status(502).send(`UNIPASS request failed: ${describeUpstreamError(error)}`);
	}
});
