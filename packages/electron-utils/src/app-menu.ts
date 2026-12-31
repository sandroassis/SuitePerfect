/// Localized replacements for Electron role menus, whose built-in labels are
/// English-only and (for role:'windowMenu' on Windows/Linux) follow macOS
/// conventions (Zoom, Ctrl+M minimize, Bring All to Front).
import type { MenuItemConstructorOptions, WebContents } from 'electron'
import { baseLang, contextMenuLabels, type ContextMenuLabels } from './context-menu'

export interface AppMenuLabels extends ContextMenuLabels {
  window: string
  minimize: string
  zoom: string
  front: string
  closeWindow: string
  edit: string
  undo: string
  redo: string
  pasteAndMatchStyle: string
  delete: string
  substitutions: string
  showSubstitutions: string
  smartQuotes: string
  smartDashes: string
  textReplacement: string
  speech: string
  startSpeaking: string
  stopSpeaking: string
  view: string
  reload: string
  forceReload: string
  toggleDevTools: string
  actualSize: string
  zoomIn: string
  zoomOut: string
  fullscreen: string
  help: string
  about: string
  checkUpdates: string
  version: string
  settings: string
  nameWithAi: string
  services: string
  hide: string
  hideOthers: string
  unhide: string
  quit: string
}

type Labels = Omit<AppMenuLabels, keyof ContextMenuLabels>
type MacExtraKeys =
  | 'zoom'
  | 'front'
  | 'pasteAndMatchStyle'
  | 'substitutions'
  | 'showSubstitutions'
  | 'smartQuotes'
  | 'smartDashes'
  | 'textReplacement'
  | 'speech'
  | 'startSpeaking'
  | 'stopSpeaking'
  | 'services'
  | 'hide'
  | 'hideOthers'
  | 'unhide'
  | 'quit'
type LangLabels = Omit<Labels, MacExtraKeys> & Partial<Pick<Labels, MacExtraKeys>>

const EN: Labels = {
  window: 'Window',
  minimize: 'Minimize',
  zoom: 'Zoom',
  front: 'Bring All to Front',
  closeWindow: 'Close Window',
  edit: 'Edit',
  undo: 'Undo',
  redo: 'Redo',
  pasteAndMatchStyle: 'Paste and Match Style',
  delete: 'Delete',
  substitutions: 'Substitutions',
  showSubstitutions: 'Show Substitutions',
  smartQuotes: 'Smart Quotes',
  smartDashes: 'Smart Dashes',
  textReplacement: 'Text Replacement',
  speech: 'Speech',
  startSpeaking: 'Start Speaking',
  stopSpeaking: 'Stop Speaking',
  view: 'View',
  reload: 'Reload',
  forceReload: 'Force Reload',
  toggleDevTools: 'Developer Tools',
  actualSize: 'Actual Size',
  zoomIn: 'Zoom In',
  zoomOut: 'Zoom Out',
  fullscreen: 'Full Screen',
  help: 'Help',
  about: 'About SuitePerfect',
  checkUpdates: 'Check for Updates…',
  version: 'Version',
  settings: 'Settings…',
  nameWithAi: 'Name with AI…',
  services: 'Services',
  hide: 'Hide',
  hideOthers: 'Hide Others',
  unhide: 'Show All',
  quit: 'Quit',
}

// Shared table, same rationale as context-menu.ts: one copy instead of
// 15 keys × 20 languages per app dictionary.
const LABELS: Record<string, LangLabels> = {
  zh: {
    window: '窗口',
    minimize: '最小化',
    closeWindow: '关闭窗口',
    edit: '编辑',
    undo: '撤销',
    redo: '重做',
    delete: '删除',
    view: '视图',
    reload: '重新加载',
    forceReload: '强制重新加载',
    toggleDevTools: '开发者工具',
    actualSize: '实际大小',
    zoomIn: '放大',
    zoomOut: '缩小',
    fullscreen: '全屏',
    help: '帮助',
    about: '关于 SuitePerfect',
    checkUpdates: '检查更新…',
    version: '版本',
    nameWithAi: '用 AI 命名…',
    settings: '设置…',
  },
  en: EN,
  ja: {
    window: 'ウィンドウ',
    minimize: '最小化',
    closeWindow: 'ウィンドウを閉じる',
    edit: '編集',
    undo: '元に戻す',
    redo: 'やり直す',
    delete: '削除',
    view: '表示',
    reload: '再読み込み',
    forceReload: '強制的に再読み込み',
    toggleDevTools: '開発者ツール',
    actualSize: '実際のサイズ',
    zoomIn: '拡大',
    zoomOut: '縮小',
    fullscreen: 'フルスクリーン',
    help: 'ヘルプ',
    about: 'SuitePerfect について',
    checkUpdates: '更新を確認…',
    version: 'バージョン',
    nameWithAi: 'AI で名前を変更…',
    settings: '設定…',
  },
  ko: {
    window: '창',
    minimize: '최소화',
    closeWindow: '창 닫기',
    edit: '편집',
    undo: '실행 취소',
    redo: '다시 실행',
    delete: '삭제',
    view: '보기',
    reload: '새로고침',
    forceReload: '강제 새로고침',
    toggleDevTools: '개발자 도구',
    actualSize: '실제 크기',
    zoomIn: '확대',
    zoomOut: '축소',
    fullscreen: '전체 화면',
    help: '도움말',
    about: 'SuitePerfect 정보',
    checkUpdates: '업데이트 확인…',
    version: '버전',
    nameWithAi: 'AI로 이름 지정…',
    settings: '설정…',
  },
  fr: {
    window: 'Fenêtre',
    minimize: 'Réduire',
    closeWindow: 'Fermer la fenêtre',
    edit: 'Édition',
    undo: 'Annuler',
    redo: 'Rétablir',
    delete: 'Supprimer',
    view: 'Affichage',
    reload: 'Recharger',
    forceReload: 'Forcer le rechargement',
    toggleDevTools: 'Outils de développement',
    actualSize: 'Taille réelle',
    zoomIn: 'Zoom avant',
    zoomOut: 'Zoom arrière',
    fullscreen: 'Plein écran',
    help: 'Aide',
    about: 'À propos de SuitePerfect',
    checkUpdates: 'Rechercher les mises à jour…',
    version: 'Version',
    nameWithAi: "Nommer avec l'IA…",
    settings: 'Réglages…',
  },
  de: {
    window: 'Fenster',
    minimize: 'Minimieren',
    closeWindow: 'Fenster schließen',
    edit: 'Bearbeiten',
    undo: 'Rückgängig',
    redo: 'Wiederholen',
    delete: 'Löschen',
    view: 'Ansicht',
    reload: 'Neu laden',
    forceReload: 'Erzwungenes Neuladen',
    toggleDevTools: 'Entwicklertools',
    actualSize: 'Originalgröße',
    zoomIn: 'Vergrößern',
    zoomOut: 'Verkleinern',
    fullscreen: 'Vollbild',
    help: 'Hilfe',
    about: 'Über SuitePerfect',
    checkUpdates: 'Nach Updates suchen…',
    version: 'Version',
    nameWithAi: 'Mit KI benennen…',
    settings: 'Einstellungen…',
  },
  es: {
    window: 'Ventana',
    minimize: 'Minimizar',
    closeWindow: 'Cerrar ventana',
    edit: 'Edición',
    undo: 'Deshacer',
    redo: 'Rehacer',
    delete: 'Eliminar',
    view: 'Ver',
    reload: 'Recargar',
    forceReload: 'Forzar recarga',
    toggleDevTools: 'Herramientas de desarrollo',
    actualSize: 'Tamaño real',
    zoomIn: 'Acercar',
    zoomOut: 'Alejar',
    fullscreen: 'Pantalla completa',
    help: 'Ayuda',
    about: 'Acerca de SuitePerfect',
    checkUpdates: 'Buscar actualizaciones…',
    version: 'Versión',
    nameWithAi: 'Nombrar con IA…',
    settings: 'Ajustes…',
  },
  th: {
    window: 'หน้าต่าง',
    minimize: 'ย่อเล็กสุด',
    closeWindow: 'ปิดหน้าต่าง',
    edit: 'แก้ไข',
    undo: 'เลิกทำ',
    redo: 'ทำซ้ำ',
    delete: 'ลบ',
    view: 'มุมมอง',
    reload: 'โหลดใหม่',
    forceReload: 'บังคับโหลดใหม่',
    toggleDevTools: 'เครื่องมือนักพัฒนา',
    actualSize: 'ขนาดจริง',
    zoomIn: 'ขยาย',
    zoomOut: 'ย่อ',
    fullscreen: 'เต็มหน้าจอ',
    help: 'วิธีใช้',
    about: 'เกี่ยวกับ SuitePerfect',
    checkUpdates: 'ตรวจหาการอัปเดต…',
    version: 'เวอร์ชัน',
    nameWithAi: 'ตั้งชื่อด้วย AI…',
    settings: 'การตั้งค่า…',
  },
  id: {
    window: 'Jendela',
    minimize: 'Minimalkan',
    closeWindow: 'Tutup Jendela',
    edit: 'Edit',
    undo: 'Urungkan',
    redo: 'Ulangi',
    delete: 'Hapus',
    view: 'Tampilan',
    reload: 'Muat Ulang',
    forceReload: 'Paksa Muat Ulang',
    toggleDevTools: 'Alat Pengembang',
    actualSize: 'Ukuran Sebenarnya',
    zoomIn: 'Perbesar',
    zoomOut: 'Perkecil',
    fullscreen: 'Layar Penuh',
    help: 'Bantuan',
    about: 'Tentang SuitePerfect',
    checkUpdates: 'Periksa Pembaruan…',
    version: 'Versi',
    nameWithAi: 'Beri nama dengan AI…',
    settings: 'Pengaturan…',
  },
  ru: {
    window: 'Окно',
    minimize: 'Свернуть',
    closeWindow: 'Закрыть окно',
    edit: 'Правка',
    undo: 'Отменить',
    redo: 'Повторить',
    delete: 'Удалить',
    view: 'Вид',
    reload: 'Перезагрузить',
    forceReload: 'Принудительно перезагрузить',
    toggleDevTools: 'Инструменты разработчика',
    actualSize: 'Реальный размер',
    zoomIn: 'Увеличить',
    zoomOut: 'Уменьшить',
    fullscreen: 'Полноэкранный режим',
    help: 'Справка',
    about: 'О SuitePerfect',
    checkUpdates: 'Проверить обновления…',
    version: 'Версия',
    nameWithAi: 'Назвать с помощью ИИ…',
    settings: 'Настройки…',
  },
  ar: {
    window: 'نافذة',
    minimize: 'تصغير',
    closeWindow: 'إغلاق النافذة',
    edit: 'تحرير',
    undo: 'تراجع',
    redo: 'إعادة',
    delete: 'حذف',
    view: 'عرض',
    reload: 'إعادة التحميل',
    forceReload: 'فرض إعادة التحميل',
    toggleDevTools: 'أدوات المطور',
    actualSize: 'الحجم الفعلي',
    zoomIn: 'تكبير',
    zoomOut: 'تصغير العرض',
    fullscreen: 'ملء الشاشة',
    help: 'تعليمات',
    about: 'حول SuitePerfect',
    checkUpdates: 'التحقق من التحديثات…',
    version: 'الإصدار',
    nameWithAi: 'التسمية بالذكاء الاصطناعي…',
    settings: 'الإعدادات…',
  },
  pt: {
    window: 'Janela',
    minimize: 'Minimizar',
    zoom: 'Zoom',
    front: 'Trazer Tudo para a Frente',
    closeWindow: 'Fechar Janela',
    edit: 'Editar',
    undo: 'Desfazer',
    redo: 'Refazer',
    pasteAndMatchStyle: 'Colar com o Mesmo Estilo',
    delete: 'Excluir',
    substitutions: 'Substituições',
    showSubstitutions: 'Mostrar Substituições',
    smartQuotes: 'Aspas Inteligentes',
    smartDashes: 'Traços Inteligentes',
    textReplacement: 'Substituição de Texto',
    speech: 'Fala',
    startSpeaking: 'Começar a Falar',
    stopSpeaking: 'Parar de Falar',
    view: 'Exibir',
    reload: 'Recarregar',
    forceReload: 'Forçar Recarregamento',
    toggleDevTools: 'Ferramentas do Desenvolvedor',
    actualSize: 'Tamanho Real',
    zoomIn: 'Ampliar',
    zoomOut: 'Reduzir',
    fullscreen: 'Tela Cheia',
    help: 'Ajuda',
    about: 'Sobre o SuitePerfect',
    checkUpdates: 'Procurar atualizações…',
    version: 'Versão',
    nameWithAi: 'Nomear com IA…',
    settings: 'Configurações…',
    services: 'Serviços',
    hide: 'Ocultar',
    hideOthers: 'Ocultar Outros',
    unhide: 'Mostrar Tudo',
    quit: 'Encerrar',
  },
  it: {
    window: 'Finestra',
    minimize: 'Riduci a icona',
    closeWindow: 'Chiudi finestra',
    edit: 'Modifica',
    undo: 'Annulla',
    redo: 'Ripeti',
    delete: 'Elimina',
    view: 'Visualizza',
    reload: 'Ricarica',
    forceReload: 'Forza ricarica',
    toggleDevTools: 'Strumenti di sviluppo',
    actualSize: 'Dimensioni effettive',
    zoomIn: 'Ingrandisci',
    zoomOut: 'Riduci',
    fullscreen: 'Schermo intero',
    help: 'Aiuto',
    about: 'Informazioni su SuitePerfect',
    checkUpdates: 'Controlla aggiornamenti…',
    version: 'Versione',
    nameWithAi: 'Assegna un nome con IA…',
    settings: 'Impostazioni…',
  },
  pl: {
    window: 'Okno',
    minimize: 'Minimalizuj',
    closeWindow: 'Zamknij okno',
    edit: 'Edycja',
    undo: 'Cofnij',
    redo: 'Ponów',
    delete: 'Usuń',
    view: 'Widok',
    reload: 'Załaduj ponownie',
    forceReload: 'Wymuś ponowne załadowanie',
    toggleDevTools: 'Narzędzia deweloperskie',
    actualSize: 'Rzeczywisty rozmiar',
    zoomIn: 'Powiększ',
    zoomOut: 'Pomniejsz',
    fullscreen: 'Pełny ekran',
    help: 'Pomoc',
    about: 'O programie SuitePerfect',
    checkUpdates: 'Sprawdź aktualizacje…',
    version: 'Wersja',
    nameWithAi: 'Nazwij za pomocą AI…',
    settings: 'Ustawienia…',
  },
  cs: {
    window: 'Okno',
    minimize: 'Minimalizovat',
    closeWindow: 'Zavřít okno',
    edit: 'Úpravy',
    undo: 'Zpět',
    redo: 'Znovu',
    delete: 'Odstranit',
    view: 'Zobrazení',
    reload: 'Znovu načíst',
    forceReload: 'Vynutit znovunačtení',
    toggleDevTools: 'Nástroje pro vývojáře',
    actualSize: 'Skutečná velikost',
    zoomIn: 'Přiblížit',
    zoomOut: 'Oddálit',
    fullscreen: 'Celá obrazovka',
    help: 'Nápověda',
    about: 'O aplikaci SuitePerfect',
    checkUpdates: 'Zkontrolovat aktualizace…',
    version: 'Verze',
    nameWithAi: 'Pojmenovat pomocí AI…',
    settings: 'Nastavení…',
  },
  nl: {
    window: 'Venster',
    minimize: 'Minimaliseren',
    closeWindow: 'Venster sluiten',
    edit: 'Bewerken',
    undo: 'Ongedaan maken',
    redo: 'Opnieuw',
    delete: 'Verwijderen',
    view: 'Beeld',
    reload: 'Opnieuw laden',
    forceReload: 'Geforceerd opnieuw laden',
    toggleDevTools: 'Ontwikkelaarstools',
    actualSize: 'Ware grootte',
    zoomIn: 'Inzoomen',
    zoomOut: 'Uitzoomen',
    fullscreen: 'Volledig scherm',
    help: 'Help',
    about: 'Over SuitePerfect',
    checkUpdates: 'Controleren op updates…',
    version: 'Versie',
    nameWithAi: 'Naam geven met AI…',
    settings: 'Instellingen…',
  },
  ms: {
    window: 'Tetingkap',
    minimize: 'Minimumkan',
    closeWindow: 'Tutup Tetingkap',
    edit: 'Edit',
    undo: 'Buat Asal',
    redo: 'Buat Semula',
    delete: 'Padam',
    view: 'Paparan',
    reload: 'Muat Semula',
    forceReload: 'Paksa Muat Semula',
    toggleDevTools: 'Alat Pembangun',
    actualSize: 'Saiz Sebenar',
    zoomIn: 'Zum Masuk',
    zoomOut: 'Zum Keluar',
    fullscreen: 'Skrin Penuh',
    help: 'Bantuan',
    about: 'Perihal SuitePerfect',
    checkUpdates: 'Semak Kemas Kini…',
    version: 'Versi',
    nameWithAi: 'Namakan dengan AI…',
    settings: 'Tetapan…',
  },
  he: {
    window: 'חלון',
    minimize: 'מזער',
    closeWindow: 'סגור חלון',
    edit: 'עריכה',
    undo: 'בטל',
    redo: 'בצע שוב',
    delete: 'מחק',
    view: 'תצוגה',
    reload: 'טען מחדש',
    forceReload: 'טען מחדש בכפייה',
    toggleDevTools: 'כלי מפתחים',
    actualSize: 'גודל בפועל',
    zoomIn: 'הגדל',
    zoomOut: 'הקטן',
    fullscreen: 'מסך מלא',
    help: 'עזרה',
    about: 'אודות SuitePerfect',
    checkUpdates: 'בדוק עדכונים…',
    version: 'גרסה',
    nameWithAi: 'מתן שם באמצעות AI…',
    settings: 'הגדרות…',
  },
  hi: {
    window: 'विंडो',
    minimize: 'छोटा करें',
    closeWindow: 'विंडो बंद करें',
    edit: 'संपादन',
    undo: 'पूर्ववत करें',
    redo: 'फिर से करें',
    delete: 'हटाएँ',
    view: 'दृश्य',
    reload: 'पुनः लोड करें',
    forceReload: 'बलपूर्वक पुनः लोड करें',
    toggleDevTools: 'डेवलपर टूल',
    actualSize: 'वास्तविक आकार',
    zoomIn: 'ज़ूम इन',
    zoomOut: 'ज़ूम आउट',
    fullscreen: 'पूर्ण स्क्रीन',
    help: 'सहायता',
    about: 'SuitePerfect के बारे में',
    checkUpdates: 'अपडेट जांचें…',
    version: 'संस्करण',
    nameWithAi: 'AI से नाम दें…',
    settings: 'सेटिंग्स…',
  },
  vi: {
    window: 'Cửa sổ',
    minimize: 'Thu nhỏ',
    closeWindow: 'Đóng cửa sổ',
    edit: 'Chỉnh sửa',
    undo: 'Hoàn tác',
    redo: 'Làm lại',
    delete: 'Xóa',
    view: 'Xem',
    reload: 'Tải lại',
    forceReload: 'Buộc tải lại',
    toggleDevTools: 'Công cụ nhà phát triển',
    actualSize: 'Kích cỡ thực',
    zoomIn: 'Phóng to',
    zoomOut: 'Thu nhỏ',
    fullscreen: 'Toàn màn hình',
    help: 'Trợ giúp',
    about: 'Giới thiệu SuitePerfect',
    checkUpdates: 'Kiểm tra bản cập nhật…',
    version: 'Phiên bản',
    nameWithAi: 'Đặt tên bằng AI…',
    settings: 'Cài đặt…',
  },
  tr: {
    window: 'Pencere',
    minimize: 'Simge Durumuna Küçült',
    closeWindow: 'Pencereyi Kapat',
    edit: 'Düzenle',
    undo: 'Geri Al',
    redo: 'Yinele',
    delete: 'Sil',
    view: 'Görünüm',
    reload: 'Yeniden Yükle',
    forceReload: 'Zorla Yeniden Yükle',
    toggleDevTools: 'Geliştirici Araçları',
    actualSize: 'Gerçek Boyut',
    zoomIn: 'Yakınlaştır',
    zoomOut: 'Uzaklaştır',
    fullscreen: 'Tam Ekran',
    help: 'Yardım',
    about: 'SuitePerfect Hakkında',
    checkUpdates: 'Güncellemeleri Denetle…',
    version: 'Sürüm',
    nameWithAi: 'AI ile adlandır…',
    settings: 'Ayarlar…',
  },
  hu: {
    window: 'Ablak',
    minimize: 'Kis méret',
    closeWindow: 'Ablak bezárása',
    edit: 'Szerkesztés',
    undo: 'Visszavonás',
    redo: 'Újra',
    delete: 'Törlés',
    view: 'Nézet',
    reload: 'Újratöltés',
    forceReload: 'Kényszerített újratöltés',
    toggleDevTools: 'Fejlesztői eszközök',
    actualSize: 'Tényleges méret',
    zoomIn: 'Nagyítás',
    zoomOut: 'Kicsinyítés',
    fullscreen: 'Teljes képernyő',
    help: 'Súgó',
    about: 'A SuitePerfect névjegye',
    checkUpdates: 'Frissítések keresése…',
    version: 'Verzió',
    nameWithAi: 'Elnevezés AI-jal…',
    settings: 'Beállítások…',
  },
  'zh-TW': {
    window: '視窗',
    minimize: '最小化',
    closeWindow: '關閉視窗',
    edit: '編輯',
    undo: '復原',
    redo: '重做',
    delete: '刪除',
    view: '檢視',
    reload: '重新載入',
    forceReload: '強制重新載入',
    toggleDevTools: '開發人員工具',
    actualSize: '實際大小',
    zoomIn: '放大',
    zoomOut: '縮小',
    fullscreen: '全螢幕',
    help: '說明',
    about: '關於 SuitePerfect',
    checkUpdates: '檢查更新…',
    version: '版本',
    nameWithAi: '用 AI 命名…',
    settings: '設定…',
  },
}

export function appMenuLabels(lang: string): AppMenuLabels {
  return {
    ...contextMenuLabels(lang),
    ...EN,
    ...(LABELS[lang] ?? LABELS[baseLang(lang)] ?? {}),
  }
}

/** macOS keeps the native window role + localized Minimize/Zoom/Front items
 * (Electron's built-in role:'windowMenu' expands to English-only labels);
 * Windows/Linux gets only conventional items — no Zoom/Front, and no Ctrl+M
 * accelerator since Windows has no menu shortcut for minimize. */
export function windowMenuTemplate(
  platform: NodeJS.Platform,
  labels: AppMenuLabels,
): MenuItemConstructorOptions {
  if (platform === 'darwin') {
    return {
      role: 'window',
      label: labels.window,
      submenu: [
        { role: 'minimize', label: labels.minimize },
        { role: 'zoom', label: labels.zoom },
        { type: 'separator' },
        { role: 'front', label: labels.front },
      ],
    }
  }
  return {
    label: labels.window,
    submenu: [
      { label: labels.minimize, click: (_item, win) => win?.minimize() },
      { type: 'separator' },
      { label: labels.closeWindow, click: (_item, win) => win?.close() },
    ],
  }
}

/** Localized Edit menu across platforms. Electron's built-in role:'editMenu'
 * expands to hardcoded English strings even on localized macOS systems, so on
 * darwin we spell out the full native role submenu (including Paste and Match
 * Style, Substitutions and Speech) with localized labels. */
export function editMenuTemplate(
  platform: NodeJS.Platform,
  labels: AppMenuLabels,
): MenuItemConstructorOptions {
  if (platform === 'darwin') {
    return {
      label: labels.edit,
      submenu: [
        { role: 'undo', label: labels.undo },
        { role: 'redo', label: labels.redo },
        { type: 'separator' },
        { role: 'cut', label: labels.cut },
        { role: 'copy', label: labels.copy },
        { role: 'paste', label: labels.paste },
        { role: 'pasteAndMatchStyle', label: labels.pasteAndMatchStyle },
        { role: 'delete', label: labels.delete },
        { role: 'selectAll', label: labels.selectAll },
        { type: 'separator' },
        {
          label: labels.substitutions,
          submenu: [
            { role: 'showSubstitutions', label: labels.showSubstitutions },
            { type: 'separator' },
            { role: 'toggleSmartQuotes', label: labels.smartQuotes },
            { role: 'toggleSmartDashes', label: labels.smartDashes },
            { role: 'toggleTextReplacement', label: labels.textReplacement },
          ],
        },
        {
          label: labels.speech,
          submenu: [
            { role: 'startSpeaking', label: labels.startSpeaking },
            { role: 'stopSpeaking', label: labels.stopSpeaking },
          ],
        },
      ],
    }
  }
  return {
    label: labels.edit,
    submenu: [
      { role: 'undo', label: labels.undo },
      { role: 'redo', label: labels.redo },
      { type: 'separator' },
      { role: 'cut', label: labels.cut },
      { role: 'copy', label: labels.copy },
      { role: 'paste', label: labels.paste },
      { role: 'delete', label: labels.delete },
      { type: 'separator' },
      { role: 'selectAll', label: labels.selectAll },
    ],
  }
}

let lastDetachedDevToolsTarget: WebContents | undefined

/** role:'toggleDevTools' docks DevTools into the window, where the shell's
 * WebContentsView tabs are stacked above it and occlude it — open detached
 * instead, keeping the role's accelerator and toggle semantics. */
export function toggleDevToolsItem(labels: AppMenuLabels): MenuItemConstructorOptions {
  return {
    label: labels.toggleDevTools,
    accelerator: process.platform === 'darwin' ? 'Alt+Command+I' : 'Ctrl+Shift+I',
    click: async () => {
      const { webContents } = await import('electron')
      const focused = webContents.getFocusedWebContents()
      const previous =
        lastDetachedDevToolsTarget && !lastDetachedDevToolsTarget.isDestroyed()
          ? lastDetachedDevToolsTarget
          : undefined
      const wc = !focused || focused === previous?.devToolsWebContents ? previous : focused
      if (!wc) return
      if (wc.isDevToolsOpened()) {
        wc.closeDevTools()
        if (wc === lastDetachedDevToolsTarget) lastDetachedDevToolsTarget = undefined
      } else {
        wc.openDevTools({ mode: 'detach' })
        lastDetachedDevToolsTarget = wc
      }
    },
  }
}

export interface ViewMenuOptions {
  /** Reload / Force Reload / DevTools (default on) */
  readonly devItems?: boolean
  /** Actual Size / Zoom In / Zoom Out page-zoom roles (default on) */
  readonly pageZoom?: boolean
}

/**
 * role:'viewMenu' expands identically on every platform, so no branch. Menu
 * accelerators beat renderer key handlers on macOS, so apps whose document
 * shortcuts collide with ⌘R / ⌘0 / ⌘+ / ⌘- opt those groups out.
 */
export function viewMenuTemplate(
  labels: AppMenuLabels,
  { devItems = true, pageZoom = true }: ViewMenuOptions = {},
): MenuItemConstructorOptions {
  const groups: MenuItemConstructorOptions[][] = []
  if (devItems) {
    groups.push([
      { role: 'reload', label: labels.reload },
      { role: 'forceReload', label: labels.forceReload },
      toggleDevToolsItem(labels),
    ])
  }
  if (pageZoom) {
    groups.push([
      { role: 'resetZoom', label: labels.actualSize },
      { role: 'zoomIn', label: labels.zoomIn },
      { role: 'zoomOut', label: labels.zoomOut },
    ])
  }
  groups.push([{ role: 'togglefullscreen', label: labels.fullscreen }])
  return {
    label: labels.view,
    submenu: groups.flatMap((group, index) =>
      index === 0 ? group : [{ type: 'separator' }, ...group],
    ),
  }
}

/** The manual update check lives in the shell (electron-updater and its
 * result dialogs), while the menus that expose it are built here — the shell
 * injects the check at startup. Read at click time, so registration order
 * relative to menu construction doesn't matter; until registered the menu
 * entry no-ops and the About dialog doesn't offer the button. */
let updateCheckInvoker: (() => void) | null = null

export function setUpdateCheckInvoker(invoke: (() => void) | null): void {
  updateCheckInvoker = invoke
}

/** Help > Check for Updates…: user-triggered update check (sits right above
 * About, like Word). The shell-injected check owns all feedback: the update
 * window when newer exists, "you're up to date (version x)" otherwise. */
export function checkUpdatesMenuItem(labels: AppMenuLabels): MenuItemConstructorOptions {
  return {
    label: labels.checkUpdates,
    click: () => updateCheckInvoker?.(),
  }
}

let aboutWindow: import('electron').BrowserWindow | null = null

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
}

async function openAboutWindow(labels: AppMenuLabels): Promise<void> {
  const { app, BrowserWindow, clipboard, shell } = await import('electron')
  if (aboutWindow && !aboutWindow.isDestroyed()) {
    aboutWindow.focus()
    return
  }

  const version = app.getVersion()
  const electronVer = process.versions.electron ?? ''
  const chromeVer = process.versions.chrome ?? ''
  const nodeVer = process.versions.node ?? ''
  const platformInfo = `${process.platform} (${process.arch})`
  const canCheck = updateCheckInvoker !== null
  const diagText = [
    `SuitePerfect ${version}`,
    `Electron ${electronVer} · Chromium ${chromeVer} · Node ${nodeVer}`,
    `Sistema: ${platformInfo}`,
    `Repositório: https://github.com/sandroassis/SuitePerfect`,
  ].join('\n')

  const isPt = labels.about.toLowerCase().startsWith('sobre')
  const tagline = isPt
    ? 'Suíte Office Desktop com IA integrada, formatos nativos .sp* e fórmulas em Português do Brasil.'
    : 'Desktop Office Suite with integrated AI, native .sp* formats and PT-BR formulas.'
  const btnCopyLabel = isPt ? 'Copiar diagnóstico' : labels.copy
  const btnCopiedLabel = isPt ? 'Copiado!' : 'Copied!'
  const btnCloseLabel = isPt ? 'Fechar' : 'Close'
  const btnGithubLabel = 'GitHub'
  const modules: readonly (readonly [string, string])[] = isPt
    ? [
        ['Documentos', '.spdoc'],
        ['Planilhas', '.spsheet'],
        ['Apresentações', '.spslide'],
        ['PDF', '.sppdf'],
        ['Markdown', '.spmd'],
        ['HTML', '.sphtml'],
        ['Quadro Branco', '.spboard'],
      ]
    : [
        ['Docs', '.spdoc'],
        ['Sheets', '.spsheet'],
        ['Slides', '.spslide'],
        ['PDF', '.sppdf'],
        ['Markdown', '.spmd'],
        ['HTML', '.sphtml'],
        ['Whiteboard', '.spboard'],
      ]

  const modulePills = modules
    .map(
      ([name, ext]) =>
        `<span class="pill"><strong>${escapeHtml(name)}</strong> <code>${escapeHtml(ext)}</code></span>`,
    )
    .join('')

  const html = `<!doctype html>
<html lang="${isPt ? 'pt-BR' : 'en'}">
<head>
<meta charset="utf-8" />
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; script-src 'unsafe-inline'; img-src data:;" />
<title>${escapeHtml(labels.about)}</title>
<style>
  :root {
    --bg: #ffffff;
    --surface: #f8fafc;
    --border: #e2e8f0;
    --text: #0f172a;
    --muted: #64748b;
    --accent: #4338ca;
    --accent-soft: #eef2ff;
    --btn-bg: #f1f5f9;
    --btn-hover: #e2e8f0;
  }
  @media (prefers-color-scheme: dark) {
    :root {
      --bg: #14161b;
      --surface: #1c1f26;
      --border: #2c313c;
      --text: #f1f5f9;
      --muted: #94a3b8;
      --accent: #818cf8;
      --accent-soft: rgba(99, 102, 241, 0.16);
      --btn-bg: #232730;
      --btn-hover: #2e3340;
    }
  }
  * { box-sizing: border-box; }
  body {
    margin: 0;
    padding: 24px 26px 22px;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
    background: var(--bg);
    color: var(--text);
    user-select: none;
    -webkit-font-smoothing: antialiased;
  }
  .header {
    display: flex;
    align-items: center;
    gap: 16px;
  }
  .logo {
    width: 60px;
    height: 60px;
    flex-shrink: 0;
    border-radius: 14px;
    box-shadow: 0 6px 18px rgba(67, 56, 202, 0.25);
  }
  .title-row {
    display: flex;
    align-items: center;
    gap: 10px;
  }
  h1 {
    margin: 0;
    font-size: 22px;
    font-weight: 700;
    letter-spacing: -0.02em;
  }
  .badge {
    font-size: 12px;
    font-weight: 600;
    color: var(--accent);
    background: var(--accent-soft);
    padding: 3px 9px;
    border-radius: 999px;
  }
  .tagline {
    margin: 6px 0 0;
    font-size: 13px;
    line-height: 1.45;
    color: var(--muted);
  }
  .section {
    margin-top: 18px;
    padding: 13px 14px;
    border-radius: 10px;
    background: var(--surface);
    border: 1px solid var(--border);
  }
  .section-title {
    font-size: 11px;
    font-weight: 600;
    text-transform: uppercase;
    letter-spacing: 0.05em;
    color: var(--muted);
    margin: 0 0 9px;
  }
  .pills {
    display: flex;
    flex-wrap: wrap;
    gap: 6px;
  }
  .pill {
    font-size: 12px;
    padding: 4px 8px;
    border-radius: 6px;
    background: var(--bg);
    border: 1px solid var(--border);
    color: var(--text);
  }
  .pill code {
    font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
    font-size: 11px;
    color: var(--muted);
  }
  .meta {
    display: grid;
    grid-template-columns: repeat(2, minmax(0, 1fr));
    gap: 6px 14px;
    font-size: 12px;
    color: var(--muted);
    user-select: text;
  }
  .meta strong { color: var(--text); font-weight: 600; }
  .footer {
    margin-top: 18px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    flex-wrap: wrap;
  }
  .btn-group {
    display: flex;
    gap: 8px;
    flex-wrap: wrap;
  }
  button {
    appearance: none;
    border: 1px solid var(--border);
    background: var(--btn-bg);
    color: var(--text);
    font: inherit;
    font-size: 12.5px;
    font-weight: 500;
    padding: 7px 12px;
    border-radius: 8px;
    cursor: pointer;
    transition: background 0.12s ease;
  }
  button:hover { background: var(--btn-hover); }
  button.primary {
    background: var(--accent);
    border-color: var(--accent);
    color: #ffffff;
  }
  button.primary:hover { filter: brightness(1.08); }
  .license {
    margin-top: 12px;
    font-size: 11px;
    color: var(--muted);
    text-align: center;
  }
</style>
</head>
<body>
  <div class="header">
    <svg class="logo" viewBox="0 0 240 240" fill="none" xmlns="http://www.w3.org/2000/svg">
      <rect width="240" height="240" rx="56" fill="#4338CA"/>
      <path d="M120 46L182 82L144 104L120 90L96 104L58 82L120 46Z" fill="#A5B4FC"/>
      <path d="M58 82L120 118V162L58 126V82Z" fill="#FFFFFF"/>
      <path d="M182 114L120 150V194L182 158V114Z" fill="#FFFFFF"/>
      <path d="M120 194L58 158L96 136L120 150L144 136L182 158L120 194Z" fill="#A5B4FC"/>
    </svg>
    <div>
      <div class="title-row">
        <h1>SuitePerfect</h1>
        <span class="badge">${escapeHtml(labels.version)} ${escapeHtml(version)}</span>
      </div>
      <p class="tagline">${escapeHtml(tagline)}</p>
    </div>
  </div>

  <div class="section">
    <div class="section-title">${isPt ? 'Módulos & Formatos Nativos' : 'Modules & Native Formats'}</div>
    <div class="pills">${modulePills}</div>
  </div>

  <div class="section">
    <div class="section-title">${isPt ? 'Ambiente' : 'Environment'}</div>
    <div class="meta">
      <div><strong>Electron:</strong> ${escapeHtml(electronVer)}</div>
      <div><strong>Chromium:</strong> ${escapeHtml(chromeVer)}</div>
      <div><strong>Node.js:</strong> ${escapeHtml(nodeVer)}</div>
      <div><strong>${isPt ? 'Sistema' : 'Platform'}:</strong> ${escapeHtml(platformInfo)}</div>
    </div>
  </div>

  <div class="footer">
    <div class="btn-group">
      ${canCheck ? `<button class="primary" onclick="location.href='suiteperfect-about://check-updates'">${escapeHtml(labels.checkUpdates)}</button>` : ''}
      <button id="copyBtn" onclick="location.href='suiteperfect-about://copy';this.textContent='${escapeHtml(btnCopiedLabel)}';setTimeout(()=>this.textContent='${escapeHtml(btnCopyLabel)}',1500)">${escapeHtml(btnCopyLabel)}</button>
      <button onclick="location.href='suiteperfect-about://github'">${btnGithubLabel}</button>
    </div>
    <button onclick="location.href='suiteperfect-about://close'">${escapeHtml(btnCloseLabel)}</button>
  </div>

  <div class="license">GPL-3.0 · github.com/sandroassis/SuitePerfect</div>
  <script>
    window.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') location.href = 'suiteperfect-about://close';
    });
  </script>
</body>
</html>`

  const win = new BrowserWindow({
    width: 500,
    height: 465,
    useContentSize: true,
    resizable: false,
    minimizable: false,
    maximizable: false,
    fullscreenable: false,
    title: labels.about,
    show: false,
    webPreferences: {
      nodeIntegration: false,
      contextIsolation: true,
      sandbox: true,
    },
  })
  aboutWindow = win
  win.setMenuBarVisibility(false)
  win.once('ready-to-show', () => win.show())
  win.once('closed', () => {
    if (aboutWindow === win) aboutWindow = null
  })
  win.webContents.on('will-navigate', (event, url) => {
    if (!url.startsWith('suiteperfect-about://')) return
    event.preventDefault()
    const action = url.slice('suiteperfect-about://'.length)
    if (action === 'copy') clipboard.writeText(diagText)
    else if (action === 'check-updates') updateCheckInvoker?.()
    else if (action === 'github') void shell.openExternal('https://github.com/sandroassis/SuitePerfect')
    else if (action === 'close') win.close()
  })
  await win.loadURL(`data:text/html;charset=utf-8,${encodeURIComponent(html)}`)
}

/** Help > About: rich SuitePerfect About window with version, modules,
 * environment info, copy diagnostics, GitHub link, and update check. */
export function aboutMenuItem(labels: AppMenuLabels): MenuItemConstructorOptions {
  return {
    label: labels.about,
    click: () => {
      void openAboutWindow(labels)
    },
  }
}

/** The Settings entry, shared by every app: one label, one accelerator
 * (⌘, on macOS and Ctrl+, elsewhere), one action. The shell owns the
 * Settings view, so it registers the action; an app running on its own
 * falls back to its own preferences entry. */
let settingsInvoker: (() => void) | null = null

export function setSettingsInvoker(invoke: (() => void) | null): void {
  settingsInvoker = invoke
}

export function hasSettingsInvoker(): boolean {
  return settingsInvoker !== null
}

export function settingsMenuItem(
  labels: AppMenuLabels,
  fallback?: () => void,
): MenuItemConstructorOptions {
  return {
    label: labels.settings,
    accelerator: 'CmdOrCtrl+,',
    click: () => (settingsInvoker ?? fallback)?.(),
  }
}

/** macOS application menu — the one under the app name. Electron's
 * role:'appMenu' is a fixed template, so an entry of our own means spelling
 * the menu out; the native roles keep the standard order and labels. Only
 * macOS has this menu, so every other platform gets undefined. */
export function appMenuTemplate(
  platform: NodeJS.Platform,
  labels: AppMenuLabels,
  {
    extra = [],
    appLabel = 'SuitePerfect',
  }: { extra?: MenuItemConstructorOptions[]; appLabel?: string } = {},
): MenuItemConstructorOptions | undefined {
  if (platform !== 'darwin') return undefined
  return {
    // Electron rejects a menu item that has neither label, role nor type
    label: appLabel,
    submenu: [
      aboutMenuItem(labels),
      ...extra,
      { type: 'separator' },
      { role: 'services', label: labels.services },
      { type: 'separator' },
      { role: 'hide', label: `${labels.hide} ${appLabel}` },
      { role: 'hideOthers', label: labels.hideOthers },
      { role: 'unhide', label: labels.unhide },
      { type: 'separator' },
      { role: 'quit', label: `${labels.quit} ${appLabel}` },
    ],
  }
}

/** Help menu with Check for Updates… + About; extra app-specific items go
 * before the separator. */
export function helpMenuTemplate(
  labels: AppMenuLabels,
  extraItems: MenuItemConstructorOptions[] = [],
): MenuItemConstructorOptions {
  return {
    role: 'help',
    label: labels.help,
    submenu: [
      ...extraItems,
      ...(extraItems.length > 0 ? [{ type: 'separator' } as const] : []),
      checkUpdatesMenuItem(labels),
      aboutMenuItem(labels),
    ],
  }
}
