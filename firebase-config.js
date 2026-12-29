// ============================================================
// FIREBASE & GOOGLE SHEETS CONFIGURATION (v5 — Pre-configured)
// Dono OPDs (NCI OPD & OUTREACH OPD) alag-alag Firebase rooms
// aur aapki Google Sheet mein alag-alag tabs par sync hongi!
// ============================================================

window.APP_FIREBASE_CONFIG = {
  apiKey: "AIzaSyCGk2cEN8c0dm_Rs3z1Qk_ra2keGPt1XXM",
  authDomain: "opd-lab-register.firebaseapp.com",
  projectId: "opd-lab-register",
  storageBucket: "opd-lab-register.firebasestorage.app",
  messagingSenderId: "6273342313",
  appId: "1:6273342313:web:dc8acda033bb9bb81a3bf8",
  measurementId: "G-4RX88CT6QH"
};

// Separate Firebase rooms (data kabhi mix nahi hoga)
window.DEFAULT_LAB_ROOM = "opd-lab-register";
window.DEFAULT_OUTREACH_ROOM = "opd-lab-register-outreach";

// Google Sheets Webhook URL (Dono OPDs same Google Sheet mein ALAG-ALAG tabs banayengi:
// "December 2026 NCI OPD" aur "December 2026 OUTREACH OPD")
// Agar baad mein Outreach ke liye koi dusri Google Sheet lagani ho, to Settings mein URL badal sakte hain.
window.DEFAULT_SHEET_WEBHOOK_URL = "https://script.google.com/macros/s/AKfycbxajk3XH6kne_25zfnuhmPGZUHg178XAHzioUNSqgqVT6jR_lV3hC8tqW0Awr8pxxtaZQ/exec";
window.DEFAULT_OUTREACH_SHEET_WEBHOOK_URL = "https://script.google.com/macros/s/AKfycbxajk3XH6kne_25zfnuhmPGZUHg178XAHzioUNSqgqVT6jR_lV3hC8tqW0Awr8pxxtaZQ/exec";
