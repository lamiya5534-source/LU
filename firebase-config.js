// Публичная конфигурация веб-приложения Firebase (это не секрет: доступ к данным
// защищают правила Firestore из файла firestore.rules).
export const firebaseConfig = {
  apiKey: "AIzaSyDj86u9Ux_K3JNx7n5h5SCP5BO_SWPH9BA",
  authDomain: "uchet-bd464.firebaseapp.com",
  projectId: "uchet-bd464",
  storageBucket: "uchet-bd464.firebasestorage.app",
  messagingSenderId: "966459990373",
  appId: "1:966459990373:web:6fa9490a73abf118d6c18c"
};

// Разрешённые почтовые домены (такой же список — в firestore.rules).
export const ALLOWED_DOMAINS = {
  google: ["gmail.com", "googlemail.com"],
  yandex: ["yandex.ru", "ya.ru", "yandex.com", "yandex.by", "yandex.kz", "yandex.ua"],
  mailru: ["mail.ru", "bk.ru", "list.ru", "inbox.ru", "internet.ru"]
};
