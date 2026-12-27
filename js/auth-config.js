// アカウント（Firebase Authentication）の設定。Firebaseコンソールの「プロジェクトの設定 > マイアプリ（ウェブ）」に出る値を入れる。
// これらは公開されてよい値（パスワードや秘密の鍵ではない）。空のあいだはアカウント機能を出さない。
// GAS 側にも同じ apiKey をスクリプトプロパティ FIREBASE_API_KEY として入れると、削除の制限と同期が有効になる。
window.AUTH_CONFIG = {
  apiKey: '',
  authDomain: '',
  projectId: '',
  appId: ''
};
