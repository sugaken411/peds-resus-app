// アカウントの設定。mode: 'gas'（スプレッドシートとGASで管理。今はこちら） / 'firebase'（人数が増えたら切り替え用） / ''（出さない）
// firebase にするときは authDomain・projectId・appId を入れ、GAS のスクリプトプロパティ FIREBASE_API_KEY を設定する。
window.AUTH_CONFIG = {
  mode: 'gas',
  gasUrl: 'https://script.google.com/macros/s/AKfycbxlI9ltio6I-drOn95L8qJ5zhNnVEWct96HA5GaBuknUqw2HSxgfGbOb51pfjch0fEbVQ/exec',
  authDomain: 'peds-resus-app.firebaseapp.com',
  projectId: 'peds-resus-app',
  appId: '1:623961235080:web:b7de76283c47b048d9893d'
};
