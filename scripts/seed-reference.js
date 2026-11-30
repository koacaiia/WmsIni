// 1회성 실행: reference/api 노드에 UNIPASS 키를 저장합니다.
// 필요 환경 변수: GOOGLE_APPLICATION_CREDENTIALS (서비스 계정 JSON 경로),
// UNIPASS_CARGO_KEY, UNIPASS_CONTAINER_KEY
const admin = require("firebase-admin");

const databaseURL = "https://fine-bondedwarehouse-default-rtdb.asia-southeast1.firebasedatabase.app";

const cargoKey = process.env.UNIPASS_CARGO_KEY;
const containerKey = process.env.UNIPASS_CONTAINER_KEY;

if (!cargoKey || !containerKey) {
	console.error("UNIPASS_CARGO_KEY, UNIPASS_CONTAINER_KEY 환경 변수를 설정하세요.");
	process.exit(1);
}

admin.initializeApp({
	credential: admin.credential.applicationDefault(),
	databaseURL,
});

admin
	.database()
	.ref("reference/api")
	.set({
		화물통관진행조회: cargoKey,
		컨테이너내역조회: containerKey,
	})
	.then(() => {
		console.log("reference/api 저장 완료");
		process.exit(0);
	})
	.catch((error) => {
		console.error("저장 실패:", error);
		process.exit(1);
	});
