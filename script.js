/* 日田AEDナビ - 日田市内の最寄りAEDへの徒歩最短経路 (多言語対応: 日本語 / English / 简体中文 / 한국어)
 * データ: AED.xlsx (シート「AED」/ 無ければ先頭シート)
 * 地図: Leaflet + OpenStreetMap / 経路: routing.openstreetmap.de (徒歩)
 *
 * 多言語化の仕組み
 *  - 画面の文言は下の I18N 辞書に言語ごとに記述 (言語を足すときは LANGS と I18N に追加)
 *  - index.html の固定文言は data-i18n / data-i18n-html / data-i18n-aria 属性で差し替え
 *  - AED.xlsx は「施設名_en」「住所_zh」のように 列見出し_言語コード の列があればその言語で表示、
 *    空欄なら日本語の列にフォールバック
 *  - 言語は ?lang=en の指定 > 前回の選択 > ブラウザの言語 の順で決定
 */
'use strict';

// ====== 設定 ======
const CONFIG = {
  xlsxPath: 'AED.xlsx',
  // ---- 日田市(大分県)向け設定 ----
  defaultCenter: [33.3216, 130.9419], // 初期表示位置: JR日田駅付近
  defaultZoom: 14,
  // 日田市全域を含む概算の矩形 [[南, 西], [北, 東]] (市境そのものではありません)
  cityBounds: [[33.02, 130.70], [33.50, 131.30]],
  // 現在地が取れないとき用の「出発地」候補 (概算位置。必要に応じて修正してください)
  startPoints: [
    { labelKey: 'sp.station',  lat: 33.3216, lon: 130.9419 },
    { labelKey: 'sp.mameda',   lat: 33.3205, lon: 130.9447 },
    { labelKey: 'sp.cityhall', lat: 33.3220, lon: 130.9411 },
  ],
  candidateCount: 5,                  // 直線距離の近い順に、実際の徒歩経路を調べる件数
  walkSpeedMPerMin: 80,               // 徒歩速度 (m/分) ※一般的な目安
  routeUrl: 'https://routing.openstreetmap.de/routed-foot/route/v1/foot/',
  routeTimeoutMs: 8000,
  langStorageKey: 'hita-aed-lang',
};

// ====== 言語 ======
// code: 内部コード / htmlLang: <html lang> / gmapHl: Googleマップの hl パラメータ
const LANGS = {
  ja: { label: '日本語',   htmlLang: 'ja',    gmapHl: 'ja' },
  en: { label: 'English',  htmlLang: 'en',    gmapHl: 'en' },
  zh: { label: '简体中文', htmlLang: 'zh-CN', gmapHl: 'zh-CN' },
  ko: { label: '한국어',   htmlLang: 'ko',    gmapHl: 'ko' },
};
const DEFAULT_LANG = 'ja';
const XLSX_LANGS = ['en', 'zh', 'ko']; // AED.xlsx の「列名_言語コード」で読む言語

// 文言辞書。{name} の形で値を埋め込めます。無いキーは日本語にフォールバックします。
const I18N = {
  ja: {
    'title': '日田AEDナビ - 日田市内の最寄りAEDへの最短経路',
    'meta.desc': '大分県日田市内で、現在地から最も近いAEDまでの徒歩最短経路を表示するWebアプリです。',
    'city': '日田市',
    'header.name': '日田AEDナビ',
    'header.sub': '大分県日田市',
    'lang.aria': '言語 / Language',
    'call119': '119番に通報',
    'call119.aria': '119番(救急)に電話をかける',
    'panel.aria': '操作パネル',
    'map.aria': '地図',
    'emergency': '⚠ 人が倒れたら、まず <strong>119番通報</strong> と <strong>胸骨圧迫</strong>。AEDは周囲の人に取りに行ってもらいましょう。',
    'btn.locate': '📍 現在地を取得',
    'btn.search': '🔍 最短のAEDへの経路を表示',
    'chk.avail': '今利用できるAEDのみ対象にする',
    'hint': 'GPSが使えない場合は、地図をタップ/クリックするか、下の出発地を選んでください。',
    'sp.aria': '出発地の候補',
    'sp.station': 'JR日田駅付近',
    'sp.mameda': '豆田町付近',
    'sp.cityhall': '日田市役所付近',
    'list.title': '近くのAED(直線距離順)',
    'fb.summary': 'AED.xlsx を自動で読み込めない場合',
    'fb.text': 'ファイルを直接開いている場合などは、ここからAED.xlsxを選択してください。',
    'note': '日田市内のAEDを対象としています。徒歩ルートは OpenStreetMap のデータ(routing.openstreetmap.de)で計算しています。実際の通行可否・設置状況は現地で確認してください。',
    'status.loading': 'AEDデータを読み込み中…',
    'data.loaded': 'AED {n} 件を読み込みました。「現在地を取得」を押してください。',
    'data.loadedSkipped': 'AED {n} 件を読み込みました(座標や名称が不正な {skipped} 行は除外)。「現在地を取得」を押してください。',
    'data.empty': 'AEDデータが見つかりません。AED.xlsx の列見出し(施設名/緯度/経度)を確認してください。',
    'data.loadFail': 'AED.xlsx を自動で読み込めませんでした。下のボタンからファイルを選択してください。',
    'data.fileFail': 'ファイルを読み込めませんでした。AED.xlsx の形式を確認してください。',
    'data.noLib': 'Excel読み込みライブラリ(SheetJS)を読み込めませんでした。ネットワーク接続を確認してください。',
    'lbl.gps': '現在地',
    'lbl.map': '地図で指定した地点',
    'pos.set': '{label}を出発地にしました。「最短のAEDへの経路を表示」を押してください。',
    'pos.setLoading': '{label}を出発地にしました。AEDデータを読み込み中です。',
    'pos.outside': '{label}は{city}の範囲外です。{city}内の地点を地図で指定するか、下の出発地から選んでください。',
    'geo.unsupported': 'この端末では位置情報を取得できません。地図をタップして現在地を指定してください。',
    'geo.getting': '現在地を取得しています…',
    'geo.denied': '位置情報の利用が許可されていません。ブラウザの設定を確認するか、地図をタップして現在地を指定してください。',
    'geo.failed': '現在地を取得できませんでした。地図をタップして現在地を指定してください。',
    'popup.me': '現在地',
    'popup.place': '設置場所: {v}',
    'popup.hours': '利用可能時間: {v}',
    'hours.always': '24時間',
    'avail.yes': '利用可',
    'avail.no': '時間外',
    'list.item': '直線 {dist} ・ {hours}({avail})',
    'search.running': '最短のAEDを探しています…',
    'search.none': '現在利用できるAEDが見つかりません。「今利用できるAEDのみ」のチェックを外して再検索できます。',
    'search.error': '検索中にエラーが発生しました。もう一度お試しください。',
    'res.title': '最短: {name}',
    'res.open': '到着時に利用可',
    'res.closed': '到着時は時間外の可能性',
    'res.dist': '徒歩距離',
    'res.time': '徒歩時間の目安',
    'res.approx': '約 {v}',
    'res.place': '設置場所',
    'res.hours': '利用可能時間',
    'res.hoursVal': '{hours}(到着予定 {time} 頃)',
    'res.note': '備考',
    'res.gmap': 'Googleマップで案内を開く',
    'res.apiFailed': '経路サービスに接続できなかったため、直線距離から概算しました(点線)。',
    'res.closedOnArrival': '利用可能な時間内に到着できるAEDが見つかりませんでした。最短のAEDを表示しています。時間外でも設置場所で借りられる場合があります。',
    'res.ok': '最短経路を表示しました。',
    'time.min': '{n} 分',
    'time.hm': '{h} 時間 {m} 分',
  },

  en: {
    'title': 'Hita AED Navi - Shortest route to the nearest AED in Hita City',
    'meta.desc': 'A web app that shows the shortest walking route from your location to the nearest AED in Hita City, Oita Prefecture, Japan.',
    'city': 'Hita City',
    'header.name': 'Hita AED Navi',
    'header.sub': 'Hita City, Oita',
    'lang.aria': 'Language / 言語',
    'call119': 'Call 119',
    'call119.aria': 'Call 119 (emergency / ambulance)',
    'panel.aria': 'Controls',
    'map.aria': 'Map',
    'emergency': '⚠ If someone collapses, first <strong>call 119</strong> (ambulance in Japan) and start <strong>chest compressions</strong>. Ask people nearby to bring the AED.',
    'btn.locate': '📍 Get my location',
    'btn.search': '🔍 Show route to nearest AED',
    'chk.avail': 'Only AEDs available right now',
    'hint': 'If GPS is unavailable, tap/click the map or choose a starting point below.',
    'sp.aria': 'Starting point suggestions',
    'sp.station': 'Near JR Hita Station',
    'sp.mameda': 'Near Mameda-machi',
    'sp.cityhall': 'Near Hita City Hall',
    'list.title': 'Nearby AEDs (by straight-line distance)',
    'fb.summary': "If AED.xlsx can't be loaded automatically",
    'fb.text': 'If you opened this page as a local file, choose AED.xlsx here.',
    'note': 'Covers AEDs in Hita City. Walking routes are calculated from OpenStreetMap data (routing.openstreetmap.de). Please check accessibility and AED availability on site.',
    'status.loading': 'Loading AED data…',
    'data.loaded': 'Loaded {n} AEDs. Press "Get my location".',
    'data.loadedSkipped': 'Loaded {n} AEDs ({skipped} rows with invalid coordinates or names were skipped). Press "Get my location".',
    'data.empty': 'No AED data found. Check the column headers in AED.xlsx (施設名 / 緯度 / 経度).',
    'data.loadFail': "Couldn't load AED.xlsx automatically. Please choose the file with the button below.",
    'data.fileFail': "Couldn't read the file. Please check the format of AED.xlsx.",
    'data.noLib': "Couldn't load the Excel library (SheetJS). Please check your network connection.",
    'lbl.gps': 'Your location',
    'lbl.map': 'The point you selected on the map',
    'pos.set': 'Start point set to: {label}. Press "Show route to nearest AED".',
    'pos.setLoading': 'Start point set to: {label}. AED data is still loading.',
    'pos.outside': '{label} is outside {city}. Select a point inside {city} on the map, or pick a starting point below.',
    'geo.unsupported': "This device can't provide location. Tap the map to set your location.",
    'geo.getting': 'Getting your location…',
    'geo.denied': 'Location access is not allowed. Check your browser settings, or tap the map to set your location.',
    'geo.failed': "Couldn't get your location. Tap the map to set your location.",
    'popup.me': 'Your location',
    'popup.place': 'Location: {v}',
    'popup.hours': 'Hours: {v}',
    'hours.always': '24 hours',
    'avail.yes': 'available',
    'avail.no': 'closed now',
    'list.item': '{dist} straight-line · {hours} ({avail})',
    'search.running': 'Searching for the nearest AED…',
    'search.none': 'No AED is available right now. Uncheck "Only AEDs available right now" to search again.',
    'search.error': 'An error occurred during the search. Please try again.',
    'res.title': 'Nearest: {name}',
    'res.open': 'Open on arrival',
    'res.closed': 'May be closed on arrival',
    'res.dist': 'Walking distance',
    'res.time': 'Walking time (est.)',
    'res.approx': '~{v}',
    'res.place': 'Location',
    'res.hours': 'Hours',
    'res.hoursVal': '{hours} (arrive around {time})',
    'res.note': 'Notes',
    'res.gmap': 'Open directions in Google Maps',
    'res.apiFailed': 'The routing service could not be reached, so the distance is estimated from the straight line (dotted).',
    'res.closedOnArrival': 'No AED found that is open when you would arrive. Showing the nearest one; it may still be possible to borrow it at its location outside the listed hours.',
    'res.ok': 'Shortest route displayed.',
    'time.min': '{n} min',
    'time.hm': '{h} h {m} min',
  },

  zh: {
    'title': '日田AED导航 - 前往日田市内最近AED的最短路线',
    'meta.desc': '显示从当前位置步行前往大分县日田市内最近AED的最短路线的网页应用。',
    'city': '日田市',
    'header.name': '日田AED导航',
    'header.sub': '大分县日田市',
    'lang.aria': '语言 / Language',
    'call119': '拨打119',
    'call119.aria': '拨打119(急救电话)',
    'panel.aria': '操作面板',
    'map.aria': '地图',
    'emergency': '⚠ 有人倒下时,请先<strong>拨打119</strong>(日本急救电话)并开始<strong>胸外按压</strong>。请让周围的人去取AED。',
    'btn.locate': '📍 获取当前位置',
    'btn.search': '🔍 显示前往最近AED的路线',
    'chk.avail': '仅显示当前可使用的AED',
    'hint': 'GPS不可用时,请点击地图,或在下方选择出发地。',
    'sp.aria': '出发地候选',
    'sp.station': 'JR日田站附近',
    'sp.mameda': '豆田町附近',
    'sp.cityhall': '日田市政府附近',
    'list.title': '附近的AED(按直线距离)',
    'fb.summary': '无法自动读取AED.xlsx时',
    'fb.text': '如果是直接打开本地文件,请在此选择AED.xlsx。',
    'note': '本应用以日田市内的AED为对象。步行路线根据OpenStreetMap数据(routing.openstreetmap.de)计算。实际通行情况和AED设置情况请以现场为准。',
    'status.loading': '正在读取AED数据…',
    'data.loaded': '已读取 {n} 个AED。请点击“获取当前位置”。',
    'data.loadedSkipped': '已读取 {n} 个AED(已排除坐标或名称无效的 {skipped} 行)。请点击“获取当前位置”。',
    'data.empty': '未找到AED数据。请检查AED.xlsx的列标题(施設名 / 緯度 / 経度)。',
    'data.loadFail': '无法自动读取AED.xlsx。请使用下方按钮选择文件。',
    'data.fileFail': '无法读取该文件。请检查AED.xlsx的格式。',
    'data.noLib': '无法加载Excel读取库(SheetJS)。请检查网络连接。',
    'lbl.gps': '当前位置',
    'lbl.map': '在地图上指定的地点',
    'pos.set': '已将“{label}”设为出发地。请点击“显示前往最近AED的路线”。',
    'pos.setLoading': '已将“{label}”设为出发地。AED数据正在读取中。',
    'pos.outside': '“{label}”不在{city}范围内。请在地图上指定{city}内的地点,或从下方选择出发地。',
    'geo.unsupported': '此设备无法获取位置信息。请点击地图指定当前位置。',
    'geo.getting': '正在获取当前位置…',
    'geo.denied': '未允许使用位置信息。请检查浏览器设置,或点击地图指定当前位置。',
    'geo.failed': '无法获取当前位置。请点击地图指定当前位置。',
    'popup.me': '当前位置',
    'popup.place': '设置位置:{v}',
    'popup.hours': '可使用时间:{v}',
    'hours.always': '24小时',
    'avail.yes': '可使用',
    'avail.no': '非使用时间',
    'list.item': '直线 {dist} · {hours}({avail})',
    'search.running': '正在查找最近的AED…',
    'search.none': '目前没有可使用的AED。取消勾选“仅显示当前可使用的AED”后可重新搜索。',
    'search.error': '搜索时发生错误。请重试。',
    'res.title': '最近:{name}',
    'res.open': '到达时可使用',
    'res.closed': '到达时可能不在使用时间内',
    'res.dist': '步行距离',
    'res.time': '步行时间(估计)',
    'res.approx': '约 {v}',
    'res.place': '设置位置',
    'res.hours': '可使用时间',
    'res.hoursVal': '{hours}(预计 {time} 左右到达)',
    'res.note': '备注',
    'res.gmap': '在谷歌地图中打开导航',
    'res.apiFailed': '无法连接路线服务,已根据直线距离估算(虚线)。',
    'res.closedOnArrival': '没有找到到达时处于可使用时间内的AED。已显示最近的AED。即使在非使用时间,有时也可以在设置场所借用。',
    'res.ok': '已显示最短路线。',
    'time.min': '{n} 分钟',
    'time.hm': '{h} 小时 {m} 分钟',
  },

  ko: {
    'title': '히타 AED 내비 - 히타시 내 가장 가까운 AED까지 최단 경로',
    'meta.desc': '현재 위치에서 오이타현 히타시 내 가장 가까운 AED까지의 도보 최단 경로를 표시하는 웹 앱입니다.',
    'city': '히타시',
    'header.name': '히타 AED 내비',
    'header.sub': '오이타현 히타시',
    'lang.aria': '언어 / Language',
    'call119': '119 신고',
    'call119.aria': '119(응급)에 전화하기',
    'panel.aria': '조작 패널',
    'map.aria': '지도',
    'emergency': '⚠ 사람이 쓰러지면 먼저 <strong>119에 신고</strong>(일본의 응급 번호)하고 <strong>흉부 압박</strong>을 시작하세요. AED는 주변 사람에게 가져와 달라고 부탁하세요.',
    'btn.locate': '📍 현재 위치 가져오기',
    'btn.search': '🔍 가장 가까운 AED까지 경로 표시',
    'chk.avail': '지금 사용할 수 있는 AED만 대상으로',
    'hint': 'GPS를 사용할 수 없으면 지도를 탭/클릭하거나 아래에서 출발지를 선택하세요.',
    'sp.aria': '출발지 후보',
    'sp.station': 'JR 히타역 부근',
    'sp.mameda': '마메다마치 부근',
    'sp.cityhall': '히타시청 부근',
    'list.title': '근처 AED(직선거리 순)',
    'fb.summary': 'AED.xlsx를 자동으로 불러오지 못한 경우',
    'fb.text': '파일을 직접 연 경우 등에는 여기에서 AED.xlsx를 선택하세요.',
    'note': '히타시 내의 AED를 대상으로 합니다. 도보 경로는 OpenStreetMap 데이터(routing.openstreetmap.de)로 계산합니다. 실제 통행 가능 여부와 설치 상황은 현장에서 확인하세요.',
    'status.loading': 'AED 데이터를 불러오는 중…',
    'data.loaded': 'AED {n}건을 불러왔습니다. “현재 위치 가져오기”를 눌러 주세요.',
    'data.loadedSkipped': 'AED {n}건을 불러왔습니다(좌표나 명칭이 올바르지 않은 {skipped}행은 제외). “현재 위치 가져오기”를 눌러 주세요.',
    'data.empty': 'AED 데이터를 찾을 수 없습니다. AED.xlsx의 열 제목(施設名 / 緯度 / 経度)을 확인해 주세요.',
    'data.loadFail': 'AED.xlsx를 자동으로 불러오지 못했습니다. 아래 버튼으로 파일을 선택해 주세요.',
    'data.fileFail': '파일을 읽을 수 없습니다. AED.xlsx의 형식을 확인해 주세요.',
    'data.noLib': 'Excel 읽기 라이브러리(SheetJS)를 불러오지 못했습니다. 네트워크 연결을 확인해 주세요.',
    'lbl.gps': '현재 위치',
    'lbl.map': '지도에서 지정한 지점',
    'pos.set': '“{label}”을(를) 출발지로 설정했습니다. “가장 가까운 AED까지 경로 표시”를 눌러 주세요.',
    'pos.setLoading': '“{label}”을(를) 출발지로 설정했습니다. AED 데이터를 불러오는 중입니다.',
    'pos.outside': '“{label}”은(는) {city} 범위 밖입니다. 지도에서 {city} 안의 지점을 지정하거나 아래에서 출발지를 선택해 주세요.',
    'geo.unsupported': '이 기기에서는 위치 정보를 가져올 수 없습니다. 지도를 탭하여 현재 위치를 지정해 주세요.',
    'geo.getting': '현재 위치를 가져오는 중…',
    'geo.denied': '위치 정보 사용이 허용되지 않았습니다. 브라우저 설정을 확인하거나 지도를 탭하여 현재 위치를 지정해 주세요.',
    'geo.failed': '현재 위치를 가져오지 못했습니다. 지도를 탭하여 현재 위치를 지정해 주세요.',
    'popup.me': '현재 위치',
    'popup.place': '설치 장소: {v}',
    'popup.hours': '이용 가능 시간: {v}',
    'hours.always': '24시간',
    'avail.yes': '이용 가능',
    'avail.no': '시간 외',
    'list.item': '직선 {dist} · {hours}({avail})',
    'search.running': '가장 가까운 AED를 찾는 중…',
    'search.none': '현재 이용할 수 있는 AED가 없습니다. “지금 사용할 수 있는 AED만 대상으로” 체크를 해제하고 다시 검색할 수 있습니다.',
    'search.error': '검색 중 오류가 발생했습니다. 다시 시도해 주세요.',
    'res.title': '최단: {name}',
    'res.open': '도착 시 이용 가능',
    'res.closed': '도착 시 시간 외일 수 있음',
    'res.dist': '도보 거리',
    'res.time': '도보 시간(예상)',
    'res.approx': '약 {v}',
    'res.place': '설치 장소',
    'res.hours': '이용 가능 시간',
    'res.hoursVal': '{hours}(도착 예정 {time}경)',
    'res.note': '비고',
    'res.gmap': '구글 지도에서 길 안내 열기',
    'res.apiFailed': '경로 서비스에 연결할 수 없어 직선거리로 추정했습니다(점선).',
    'res.closedOnArrival': '도착했을 때 이용 가능한 시간대인 AED를 찾지 못했습니다. 가장 가까운 AED를 표시합니다. 시간 외에도 설치 장소에서 빌릴 수 있는 경우가 있습니다.',
    'res.ok': '최단 경로를 표시했습니다.',
    'time.min': '{n}분',
    'time.hm': '{h}시간 {m}분',
  },
};

// 列見出しの別名 (Excel側の表記ゆれを吸収)
const COLUMN_ALIASES = {
  no:       ['no', 'No', 'NO', '番号'],
  name:     ['施設名', '名称', '場所名', 'name', 'Name'],
  address:  ['住所', '所在地', 'address', 'Address'],
  lat:      ['緯度', 'lat', 'Lat', 'latitude', 'Latitude'],
  lon:      ['経度', 'lon', 'lng', 'Lon', 'Lng', 'longitude', 'Longitude'],
  place:    ['設置場所', '設置位置', '場所', 'place'],
  hours:    ['利用可能時間', '利用時間', '設置時間', 'hours'],
  note:     ['備考', 'メモ', 'note'],
};
const LOCALIZED_KEYS = ['name', 'address', 'place', 'note']; // 言語別の列を読む項目

// ====== 状態 ======
const state = {
  lang: DEFAULT_LANG,
  map: null,
  aeds: [],
  user: null,            // {lat, lon}
  userMarker: null,
  aedMarkers: new Map(), // aed.id -> marker
  routeLayer: null,
  bestId: null,
  searching: false,
  status: null,          // {key, params, kind} 言語切替時に再描画するため保持
  lastResult: null,      // {best, flags} 同上
};

// ====== DOM ======
const $ = (id) => document.getElementById(id);
const el = {
  locate: $('btn-locate'),
  search: $('btn-search'),
  chkAvail: $('chk-available'),
  status: $('status'),
  result: $('result'),
  listWrap: $('list-wrap'),
  list: $('nearby-list'),
  startPoints: $('start-points'),
  fallback: $('fallback'),
  fileInput: $('file-input'),
  langSelect: $('lang-select'),
};

// ====== 多言語ユーティリティ ======
function t(key, params) {
  const dict = I18N[state.lang] || I18N[DEFAULT_LANG];
  let s = dict[key];
  if (s === undefined) s = I18N[DEFAULT_LANG][key];
  if (s === undefined) return key;
  if (params) s = s.replace(/\{(\w+)\}/g, (m, k) => (params[k] !== undefined ? params[k] : m));
  return s;
}

// データ(AED)側の言語別テキスト: 選択言語 → 日本語 の順で使う
function loc(aed, key) {
  const l = aed.loc[state.lang];
  return (l && l[key]) || aed[key];
}

function detectLang() {
  try {
    const q = new URLSearchParams(location.search).get('lang');
    if (q && LANGS[q]) return q;
  } catch (e) { /* 無視 */ }
  try {
    const saved = localStorage.getItem(CONFIG.langStorageKey);
    if (saved && LANGS[saved]) return saved;
  } catch (e) { /* localStorage が使えない環境 */ }
  const prefs = (navigator.languages && navigator.languages.length) ? navigator.languages : [navigator.language || ''];
  for (const p of prefs) {
    const code = String(p).toLowerCase().slice(0, 2);
    if (LANGS[code]) return code;
  }
  return 'en'; // 対応外の言語の訪問者には英語
}

// ====== ステータス表示 ======
function resolveParams(params) {
  const p = Object.assign({ city: t('city') }, params || {});
  if (p.labelKey) p.label = t(p.labelKey);
  return p;
}

function renderStatus() {
  if (!state.status) return;
  const { key, params, kind } = state.status;
  el.status.textContent = t(key, resolveParams(params));
  el.status.className = 'status' + (kind ? ' ' + kind : '');
}

function setStatus(key, params, kind = '') {
  state.status = { key, params, kind };
  renderStatus();
}

// ====== ユーティリティ ======
// ハバーシン公式による2点間の直線距離 (m)
function haversine(lat1, lon1, lat2, lon2) {
  const R = 6371008.8;
  const toRad = (d) => (d * Math.PI) / 180;
  const dLat = toRad(lat2 - lat1);
  const dLon = toRad(lon2 - lon1);
  const a = Math.sin(dLat / 2) ** 2 +
            Math.cos(toRad(lat1)) * Math.cos(toRad(lat2)) * Math.sin(dLon / 2) ** 2;
  return 2 * R * Math.asin(Math.sqrt(a));
}

function formatDistance(m) {
  return m < 1000 ? `${Math.round(m)} m` : `${(m / 1000).toFixed(2)} km`;
}

function formatMinutes(min) {
  const r = Math.max(1, Math.round(min));
  if (r < 60) return t('time.min', { n: r });
  return t('time.hm', { h: Math.floor(r / 60), m: r % 60 });
}

function pad2(n) { return String(n).padStart(2, '0'); }
function formatClock(d) { return `${pad2(d.getHours())}:${pad2(d.getMinutes())}`; }

function withTimeout(promise, ms) {
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => reject(new Error('timeout')), ms);
    promise.then((v) => { clearTimeout(timer); resolve(v); },
                 (e) => { clearTimeout(timer); reject(e); });
  });
}

// ====== 利用可能時間の判定 ======
// 常時(24時間・24 hours・24小时・24시간 等)/ 空欄 → 常時可。「09:00-17:00」「9:00～17:00」形式に対応 (日またぎも可)
const ALWAYS_RE = /24\s*(時間|小时|小時|시간|h|hr|hrs|hours?)|常時|終日|全天|상시|always/i;

function parseHours(text) {
  const s = String(text ?? '').trim()
    .replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xFEE0))
    .replace(/[：]/g, ':').replace(/[〜～~－―ー–—]/g, '-');
  if (s === '' || ALWAYS_RE.test(s)) return { always: true };
  const m = s.match(/(\d{1,2}):(\d{2})\s*-\s*(\d{1,2}):(\d{2})/);
  if (!m) return { always: true, unknown: true }; // 解釈できない場合は制限なし扱い
  return { always: false, start: (+m[1]) * 60 + (+m[2]), end: (+m[3]) * 60 + (+m[4]) };
}

function isAvailableAt(aed, date) {
  const h = aed.hoursParsed;
  if (h.always) return true;
  const mins = date.getHours() * 60 + date.getMinutes();
  if (h.start === h.end) return true;
  return h.start < h.end ? (mins >= h.start && mins < h.end) : (mins >= h.start || mins < h.end);
}

// 表示用の利用可能時間 (「24時間」などは選択言語の表記に直す)
function hoursLabel(aed) {
  const h = aed.hoursParsed;
  if (h.always && !h.unknown) return t('hours.always');
  return aed.hoursRaw;
}

// ====== Excel 読み込み ======
function pick(row, key, suffix = '') {
  for (const alias of COLUMN_ALIASES[key]) {
    const v = row[alias + suffix];
    if (v !== undefined && v !== '') return v;
  }
  return '';
}

function parseWorkbook(arrayBuffer) {
  const wb = XLSX.read(arrayBuffer, { type: 'array' });
  const sheetName = wb.SheetNames.includes('AED') ? 'AED' : wb.SheetNames[0];
  const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { defval: '' });

  const aeds = [];
  let skipped = 0;
  rows.forEach((row, i) => {
    const lat = parseFloat(pick(row, 'lat'));
    const lon = parseFloat(pick(row, 'lon'));
    const name = String(pick(row, 'name')).trim();
    const valid = Number.isFinite(lat) && Number.isFinite(lon) &&
                  lat >= -90 && lat <= 90 && lon >= -180 && lon <= 180;
    if (!valid || !name) { skipped++; return; }
    const hoursRaw = String(pick(row, 'hours')).trim();

    // 言語別の列 (例: 施設名_en / 住所_zh / 設置場所_ko / 備考_en)
    const locData = {};
    XLSX_LANGS.forEach((lang) => {
      locData[lang] = {};
      LOCALIZED_KEYS.forEach((key) => {
        locData[lang][key] = String(pick(row, key, '_' + lang)).trim();
      });
    });

    aeds.push({
      id: aeds.length,
      no: pick(row, 'no') || i + 1,
      name,
      address: String(pick(row, 'address')).trim(),
      lat, lon,
      place: String(pick(row, 'place')).trim(),
      hoursRaw,
      hoursParsed: parseHours(hoursRaw),
      note: String(pick(row, 'note')).trim(),
      loc: locData,
    });
  });
  return { aeds, skipped, sheetName };
}

async function loadAedData() {
  try {
    const res = await fetch(CONFIG.xlsxPath, { cache: 'no-cache' });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    applyAedData(parseWorkbook(await res.arrayBuffer()));
  } catch (err) {
    console.error(err);
    el.fallback.hidden = false;
    el.fallback.open = true;
    setStatus('data.loadFail', null, 'error');
  }
}

function applyAedData({ aeds, skipped }) {
  if (aeds.length === 0) {
    setStatus('data.empty', null, 'error');
    return;
  }
  state.aeds = aeds;
  state.lastResult = null;
  renderAedMarkers();
  const bounds = L.latLngBounds(aeds.map((a) => [a.lat, a.lon]));
  state.map.fitBounds(bounds.pad(0.15));
  el.search.disabled = !state.user;
  if (skipped) setStatus('data.loadedSkipped', { n: aeds.length, skipped }, 'ok');
  else setStatus('data.loaded', { n: aeds.length }, 'ok');
  if (state.user) updateNearbyList();
}

// ====== 地図 ======
function makeIcon(cls, label) {
  return L.divIcon({
    className: '',
    html: `<div class="pin ${cls}"><span>${label}</span></div>`,
    iconSize: [30, 30],
    iconAnchor: [15, 30],
    popupAnchor: [0, -28],
  });
}

function initMap() {
  // 日田市周辺に表示範囲を制限
  state.map = L.map('map', {
    zoomControl: true,
    minZoom: 10,
    maxBounds: L.latLngBounds(CONFIG.cityBounds).pad(0.3),
    maxBoundsViscosity: 0.8,
  }).setView(CONFIG.defaultCenter, CONFIG.defaultZoom);
  // 日田市の範囲を薄く表示
  L.rectangle(CONFIG.cityBounds, { color: '#c0392b', weight: 1, fill: false, dashArray: '4 6', interactive: false })
    .addTo(state.map);
  L.tileLayer('https://tile.openstreetmap.org/{z}/{x}/{y}.png', {
    maxZoom: 19,
    attribution: '&copy; <a href="https://www.openstreetmap.org/copyright">OpenStreetMap</a> contributors',
  }).addTo(state.map);

  // 地図のクリック/タップで現在地を手動指定
  state.map.on('click', (e) => setUserPosition(e.latlng.lat, e.latlng.lng, 'lbl.map'));
}

function buildPopup(aed) {
  const wrap = document.createElement('div');
  const title = document.createElement('strong');
  title.textContent = loc(aed, 'name');
  wrap.appendChild(title);
  const place = loc(aed, 'place');
  const lines = [
    place && t('popup.place', { v: place }),
    t('popup.hours', { v: hoursLabel(aed) }),
    loc(aed, 'address'),
  ];
  lines.filter(Boolean).forEach((text) => {
    const p = document.createElement('div');
    p.textContent = text;
    wrap.appendChild(p);
  });
  return wrap;
}

function renderAedMarkers() {
  state.aedMarkers.forEach((m) => m.remove());
  state.aedMarkers.clear();
  const now = new Date();
  state.aeds.forEach((aed) => {
    const open = isAvailableAt(aed, now);
    const marker = L.marker([aed.lat, aed.lon], {
      icon: makeIcon('aed' + (open ? '' : ' closed'), '+'),
      title: loc(aed, 'name'),
    }).addTo(state.map);
    marker.bindPopup(buildPopup(aed));
    state.aedMarkers.set(aed.id, marker);
  });
}

// 言語切替時: マーカーを作り直さずに文言だけ更新する
function refreshMarkerTexts() {
  state.aedMarkers.forEach((marker, id) => {
    const aed = state.aeds[id];
    marker.setPopupContent(buildPopup(aed));
    const elm = marker.getElement();
    if (elm) elm.setAttribute('title', loc(aed, 'name'));
  });
  if (state.userMarker) state.userMarker.setPopupContent(t('popup.me'));
}

function highlightBest(id) {
  const now = new Date();
  state.aedMarkers.forEach((marker, aedId) => {
    const aed = state.aeds[aedId];
    const open = isAvailableAt(aed, now);
    const best = aedId === id;
    marker.setIcon(makeIcon('aed' + (open ? '' : ' closed') + (best ? ' best' : ''), best ? '★' : '+'));
    marker.setZIndexOffset(best ? 1000 : 0);
  });
  state.bestId = id;
}

function clearRoute() {
  if (state.routeLayer) { state.routeLayer.remove(); state.routeLayer = null; }
  state.lastResult = null;
  el.result.hidden = true;
  if (state.bestId !== null) highlightBest(null);
}

// ====== 現在地 ======
function isInCity(lat, lon) {
  const [[s, w], [n, e]] = CONFIG.cityBounds;
  return lat >= s && lat <= n && lon >= w && lon <= e;
}

// labelKey: 出発地の呼び名の辞書キー (lbl.gps / lbl.map / sp.*)
function setUserPosition(lat, lon, labelKey) {
  if (!isInCity(lat, lon)) {
    // 日田市外: 地図の範囲外で位置が見えなくなるのを防ぐため、設定せず案内する
    setStatus('pos.outside', { labelKey }, 'warn');
    return;
  }
  state.user = { lat, lon };
  if (state.userMarker) state.userMarker.remove();
  state.userMarker = L.marker([lat, lon], { icon: makeIcon('me', '●'), zIndexOffset: 2000 })
    .addTo(state.map).bindPopup(t('popup.me'));
  clearRoute();
  el.search.disabled = state.aeds.length === 0;
  updateNearbyList();
  if (state.aeds.length) setStatus('pos.set', { labelKey }, 'ok');
  else setStatus('pos.setLoading', { labelKey });
}

function locate() {
  if (!('geolocation' in navigator)) {
    setStatus('geo.unsupported', null, 'warn');
    return;
  }
  setStatus('geo.getting');
  el.locate.disabled = true;
  navigator.geolocation.getCurrentPosition(
    (pos) => {
      el.locate.disabled = false;
      const { latitude, longitude } = pos.coords;
      setUserPosition(latitude, longitude, 'lbl.gps');
      if (state.user) state.map.setView([latitude, longitude], Math.max(state.map.getZoom(), 16));
    },
    (err) => {
      el.locate.disabled = false;
      setStatus(err.code === 1 ? 'geo.denied' : 'geo.failed', null, 'warn');
    },
    { enableHighAccuracy: true, timeout: 12000, maximumAge: 10000 }
  );
}

// ====== 近くのAED一覧 ======
function withStraightDistance() {
  const { lat, lon } = state.user;
  return state.aeds
    .map((aed) => ({ aed, straight: haversine(lat, lon, aed.lat, aed.lon) }))
    .sort((a, b) => a.straight - b.straight);
}

function updateNearbyList() {
  if (!state.user || !state.aeds.length) { el.listWrap.hidden = true; return; }
  const now = new Date();
  const items = withStraightDistance().slice(0, 5);
  el.list.replaceChildren();
  items.forEach(({ aed, straight }) => {
    const li = document.createElement('li');
    const nm = document.createElement('span');
    nm.className = 'nm';
    nm.textContent = loc(aed, 'name');
    const sub = document.createElement('span');
    sub.className = 'sub';
    sub.textContent = t('list.item', {
      dist: formatDistance(straight),
      hours: hoursLabel(aed),
      avail: t(isAvailableAt(aed, now) ? 'avail.yes' : 'avail.no'),
    });
    li.append(nm, sub);
    li.addEventListener('click', () => {
      state.map.setView([aed.lat, aed.lon], 17);
      state.aedMarkers.get(aed.id).openPopup();
    });
    el.list.appendChild(li);
  });
  el.listWrap.hidden = false;
}

// ====== 経路探索 ======
async function fetchWalkingRoute(from, to) {
  const url = `${CONFIG.routeUrl}${from.lon},${from.lat};${to.lon},${to.lat}` +
              `?overview=full&geometries=geojson`;
  const res = await withTimeout(fetch(url), CONFIG.routeTimeoutMs);
  if (!res.ok) throw new Error(`HTTP ${res.status}`);
  const data = await res.json();
  if (data.code !== 'Ok' || !data.routes || !data.routes.length) throw new Error(data.code || 'no route');
  const r = data.routes[0];
  return {
    distance: r.distance,
    // GeoJSON は [lon, lat] なので Leaflet 用に [lat, lon] へ
    latlngs: r.geometry.coordinates.map(([lo, la]) => [la, lo]),
    estimated: false,
  };
}

// 経路APIが使えない場合の代替: 直線 (距離は直線の1.3倍で概算)
function fallbackRoute(from, to) {
  const d = haversine(from.lat, from.lon, to.lat, to.lon);
  return { distance: d * 1.3, latlngs: [[from.lat, from.lon], [to.lat, to.lon]], estimated: true };
}

async function findShortest() {
  if (state.searching || !state.user || !state.aeds.length) return;
  state.searching = true;
  el.search.disabled = true;
  clearRoute();
  setStatus('search.running');

  try {
    const now = new Date();
    const onlyAvailable = el.chkAvail.checked;
    const sorted = withStraightDistance();

    // 候補: 現在利用可能なものを優先 (チェック時は利用可能のみ)
    const pool = onlyAvailable ? sorted.filter((x) => isAvailableAt(x.aed, now)) : sorted;
    if (pool.length === 0) {
      setStatus('search.none', null, 'warn');
      return;
    }
    const candidates = pool.slice(0, CONFIG.candidateCount);

    // 候補すべての徒歩経路を並列で取得し、実際の徒歩距離が最短のものを選ぶ
    const settled = await Promise.all(candidates.map(async ({ aed, straight }) => {
      try {
        return { aed, straight, route: await fetchWalkingRoute(state.user, aed) };
      } catch (e) {
        console.warn('route failed:', aed.name, e);
        return { aed, straight, route: null };
      }
    }));

    let usable = settled.filter((x) => x.route);
    let apiFailed = false;
    if (usable.length === 0) {
      apiFailed = true;
      usable = settled.map((x) => ({ ...x, route: fallbackRoute(state.user, x.aed) }));
    }

    // 到着時刻に利用可能かも考慮 (時間内のものを優先)
    usable.forEach((x) => {
      x.minutes = x.route.distance / CONFIG.walkSpeedMPerMin;
      x.arrival = new Date(now.getTime() + x.minutes * 60000);
      x.openOnArrival = isAvailableAt(x.aed, x.arrival);
    });
    const preferred = usable.filter((x) => x.openOnArrival);
    const finalists = preferred.length ? preferred : usable;
    finalists.sort((a, b) => a.route.distance - b.route.distance);
    const best = finalists[0];

    showResult(best, { apiFailed, closedOnArrival: !best.openOnArrival });
  } catch (err) {
    console.error(err);
    setStatus('search.error', null, 'error');
  } finally {
    state.searching = false;
    el.search.disabled = false;
  }
}

// ====== 結果表示 ======
function addDt(dl, term, desc) {
  const dt = document.createElement('dt'); dt.textContent = term;
  const dd = document.createElement('dd'); dd.textContent = desc;
  dl.append(dt, dd);
}

function showResult(best, flags) {
  const { aed, route } = best;
  state.lastResult = { best, flags };

  if (state.routeLayer) state.routeLayer.remove();
  state.routeLayer = L.polyline(route.latlngs, {
    color: route.estimated ? '#7a8794' : '#c0392b',
    weight: 6, opacity: 0.85,
    dashArray: route.estimated ? '8 10' : null,
  }).addTo(state.map);
  highlightBest(aed.id);
  state.map.fitBounds(state.routeLayer.getBounds().pad(0.25));

  renderResultCard();

  if (flags.apiFailed) setStatus('res.apiFailed', null, 'warn');
  else if (flags.closedOnArrival) setStatus('res.closedOnArrival', null, 'warn');
  else setStatus('res.ok', null, 'ok');
}

// 結果カード (ユーザー/Excel由来の文字列は textContent で挿入)。言語切替時にも呼ぶ
function renderResultCard() {
  if (!state.lastResult) return;
  const { best } = state.lastResult;
  const { aed, route, minutes, arrival, openOnArrival } = best;
  const approx = (v) => (route.estimated ? t('res.approx', { v }) : v);

  el.result.replaceChildren();

  const h2 = document.createElement('h2');
  h2.textContent = t('res.title', { name: loc(aed, 'name') });
  const badge = document.createElement('span');
  badge.className = 'badge ' + (openOnArrival ? 'open' : 'closed');
  badge.textContent = t(openOnArrival ? 'res.open' : 'res.closed');
  h2.append(' ', badge);
  el.result.appendChild(h2);

  const address = loc(aed, 'address');
  if (address) {
    const p = document.createElement('p');
    p.className = 'addr';
    p.textContent = address;
    el.result.appendChild(p);
  }

  const metrics = document.createElement('div');
  metrics.className = 'metrics';
  [[approx(formatDistance(route.distance)), t('res.dist')],
   [approx(formatMinutes(minutes)), t('res.time')]].forEach(([v, l]) => {
    const box = document.createElement('div'); box.className = 'metric';
    const vv = document.createElement('span'); vv.className = 'v'; vv.textContent = v;
    const ll = document.createElement('span'); ll.className = 'l'; ll.textContent = l;
    box.append(vv, ll);
    metrics.appendChild(box);
  });
  el.result.appendChild(metrics);

  const dl = document.createElement('dl');
  const place = loc(aed, 'place');
  const note = loc(aed, 'note');
  if (place) addDt(dl, t('res.place'), place);
  addDt(dl, t('res.hours'), t('res.hoursVal', { hours: hoursLabel(aed), time: formatClock(arrival) }));
  if (note) addDt(dl, t('res.note'), note);
  el.result.appendChild(dl);

  const a = document.createElement('a');
  a.className = 'gmap-link';
  a.target = '_blank';
  a.rel = 'noopener';
  a.href = 'https://www.google.com/maps/dir/?api=1' +
    `&origin=${state.user.lat},${state.user.lon}` +
    `&destination=${aed.lat},${aed.lon}&travelmode=walking` +
    `&hl=${encodeURIComponent(LANGS[state.lang].gmapHl)}`;
  a.textContent = t('res.gmap');
  el.result.appendChild(a);
  el.result.hidden = false;
}

// ====== 言語の適用 ======
function applyStaticTexts() {
  document.querySelectorAll('[data-i18n]').forEach((n) => { n.textContent = t(n.dataset.i18n); });
  // 辞書(自前・固定)のHTMLのみ。Excel等の外部データは絶対に通さないこと
  document.querySelectorAll('[data-i18n-html]').forEach((n) => { n.innerHTML = t(n.dataset.i18nHtml); });
  document.querySelectorAll('[data-i18n-aria]').forEach((n) => { n.setAttribute('aria-label', t(n.dataset.i18nAria)); });
}

function applyLanguage(lang, { save = true } = {}) {
  state.lang = LANGS[lang] ? lang : DEFAULT_LANG;
  document.documentElement.lang = LANGS[state.lang].htmlLang;
  document.title = t('title');
  const meta = document.querySelector('meta[name="description"]');
  if (meta) meta.setAttribute('content', t('meta.desc'));
  if (el.langSelect) el.langSelect.value = state.lang;

  applyStaticTexts();
  el.startPoints.querySelectorAll('button').forEach((b) => { b.textContent = t(b.dataset.labelKey); });
  refreshMarkerTexts();
  updateNearbyList();
  renderResultCard();
  renderStatus();

  if (save) {
    try { localStorage.setItem(CONFIG.langStorageKey, state.lang); } catch (e) { /* 保存できなくても動作に影響なし */ }
  }
}

// ====== 初期化 ======
function init() {
  state.lang = detectLang();

  // 言語選択
  Object.entries(LANGS).forEach(([code, info]) => {
    const o = document.createElement('option');
    o.value = code;
    o.textContent = info.label;
    el.langSelect.appendChild(o);
  });
  el.langSelect.addEventListener('change', () => applyLanguage(el.langSelect.value));

  initMap();

  // 出発地の候補ボタンを生成 (GPSが使えない場合用)
  CONFIG.startPoints.forEach((p) => {
    const b = document.createElement('button');
    b.type = 'button';
    b.className = 'chip';
    b.dataset.labelKey = p.labelKey;
    b.addEventListener('click', () => {
      setUserPosition(p.lat, p.lon, p.labelKey);
      if (state.user) state.map.setView([p.lat, p.lon], 16);
    });
    el.startPoints.appendChild(b);
  });

  el.locate.addEventListener('click', locate);
  el.search.addEventListener('click', findShortest);
  el.fileInput.addEventListener('change', async (e) => {
    const file = e.target.files && e.target.files[0];
    if (!file) return;
    try {
      applyAedData(parseWorkbook(await file.arrayBuffer()));
    } catch (err) {
      console.error(err);
      setStatus('data.fileFail', null, 'error');
    }
  });

  setStatus('status.loading');
  applyLanguage(state.lang, { save: false });

  if (typeof XLSX === 'undefined') {
    setStatus('data.noLib', null, 'error');
    return;
  }
  loadAedData();
}

document.addEventListener('DOMContentLoaded', init);
