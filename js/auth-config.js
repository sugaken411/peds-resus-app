// アカウント（Firebase Authentication）の設定。Firebaseコンソールの「プロジェクトの設定 > マイアプリ（ウェブ）」の値。
// ウェブAPIキーは GAS のスクリプトプロパティ FIREBASE_API_KEY に入れてあり、画面は起動時に GAS から受け取る
// （キーをリポジトリに書かないため）。projectId か authDomain が空のあいだはアカウント機能を出さない。
window.AUTH_CONFIG = {
  apiKey: '',
  authDomain: 'peds-resus-app.firebaseapp.com',
  projectId: 'peds-resus-app',
  appId: '1:623961235080:web:b7de76283c47b048d9893d',
  gasUrl: 'https://script.google.com/macros/s/AKfycbxlI9ltio6I-drOn95L8qJ5zhNnVEWct96HA5GaBuknUqw2HSxgfGbOb51pfjch0fEbVQ/exec'
};
