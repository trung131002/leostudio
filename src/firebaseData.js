import { db } from "./firebase";
import { doc, onSnapshot, setDoc } from "firebase/firestore";

const websiteRef = doc(db, "leodstudio", "main");
const DATA_KEYS = [
  "customers", "bookings", "concepts", "services", "staff",
  "payments", "expenses", "payroll", "feedback", "timeoff", "shifts"
];

export async function saveWebsiteData(data) {
  const { concepts, ...otherData } = data;
  // Lưu concept theo đúng tên field đang có trong Firestore của bạn.
  // setDoc merge giữ nguyên các field cũ khác như pricing/settings.
  await setDoc(websiteRef, { ...otherData, concept: concepts || [] }, { merge: true });
}

export function subscribeWebsiteData(onData, onError) {
  return onSnapshot(websiteRef, snapshot => {
    if (!snapshot.exists()) { onData(null); return; }
    const raw = snapshot.data() || {};
    const normalized = {};
    for (const key of DATA_KEYS) {
      if (key === "concepts") {
        normalized.concepts = Array.isArray(raw.concepts)
          ? raw.concepts
          : (Array.isArray(raw.concept) ? raw.concept : []);
      } else if (Array.isArray(raw[key])) {
        normalized[key] = raw[key];
      }
    }
    onData(normalized);
  }, onError);
}
