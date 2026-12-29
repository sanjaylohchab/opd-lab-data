// ============================================================
// FIREBASE & GOOGLE SHEETS CONFIGURATION (Pre-configured)
// NCI OPD aur OUTREACH OPD dono isi Firebase project par
// alag-alag collection mein live sync honge — koi mix-up nahi!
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

// NCI OPD existing room (aapka December 2026 data isi mein safe hai)
window.DEFAULT_LAB_ROOM = "opd-lab-register";

// Outreach OPD separate room
window.DEFAULT_OUTREACH_ROOM = "opd-lab-register-outreach";

// NCI OPD Google Sheets Webhook URL
window.DEFAULT_SHEET_WEBHOOK_URL = "https://script.google.com/macros/s/AKfycbxajk3XH6kne_25zfnuhmPGZUHg178XAHzioUNSqgqVT6jR_lV3hC8tqW0Awr8pxxtaZQ/exec";

// Outreach OPD Google Sheets Webhook URL (blank chhodne par Settings se apni alag ya same Sheet URL daal sakte hain)
window.DEFAULT_OUTREACH_SHEET_WEBHOOK_URL = "";
