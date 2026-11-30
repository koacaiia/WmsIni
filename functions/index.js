const { onRequest } = require("firebase-functions/v2/https");
const admin = require("firebase-admin");

admin.initializeApp();

const UNIPASS_CARGO_TRACKING_URL =
	"https://unipass.customs.go.kr:38010/ext/rest/cargCsclPrgsInfoQry/retrieveCargCsclPrgsInfo";

const ALLOWED_ORIGINS = new Set([
	"http://127.0.0.1:5500",
	"http://localhost:5500"
]);

exports.cargoTracking = onRequest({ region: "asia-northeast3", cors: false }, async (req, res) => {
	const origin = req.get("origin");
	if (origin && ALLOWED_ORIGINS.has(origin)) {
		res.set("Access-Control-Allow-Origin", origin);
		res.set("Vary", "Origin");
	}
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
			const upstream = await fetch(url);
			return { status: upstream.status, xml: await upstream.text() };
		};
		const hasNoResult = (xml) => /<tCnt>-1<\/tCnt>|<tCnt>0<\/tCnt>/.test(xml);

		let result = await queryUnipass("mblNo");
		if (result.status !== 200 || hasNoResult(result.xml)) {
			result = await queryUnipass("hblNo");
		}
		res.status(result.status).type("application/xml").send(result.xml);
	} catch (error) {
		console.error("cargoTracking proxy failed", error);
		res.status(502).send("UNIPASS request failed");
	}
});
