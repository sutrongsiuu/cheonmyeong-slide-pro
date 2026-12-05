/**
 * preload.js — Electron 프리로드 스크립트
 *
 * 역할: Electron의 보안 모델(contextIsolation)을 지키면서
 *       메인 프로세스(main.js)와 렌더러(index.html/screen.html)를
 *       안전하게 연결하는 다리 역할을 한다.
 *
 * 동작 원리:
 *   - contextBridge.exposeInMainWorld(이름, 객체) 로
 *     window.이름 = 객체 형태로 렌더러에서 접근 가능하게 만든다.
 *   - ipcRenderer.invoke / ipcRenderer.send 로 main.js에 요청을 보낸다.
 *   - 렌더러는 Node.js API에 직접 접근할 수 없고,
 *     여기서 노출한 API만 사용할 수 있으므로 보안이 유지된다.
 */

const { contextBridge, ipcRenderer } = require("electron");

const _listenerRegistry = new Map();

function registerSingleListener(channel, cb, mapper) {
  if (typeof cb !== "function") return () => {};
  const existing = _listenerRegistry.get(channel);
  if (existing) ipcRenderer.removeListener(channel, existing);
  const listener = (event, payload) => cb(mapper ? mapper(event, payload) : payload);
  _listenerRegistry.set(channel, listener);
  ipcRenderer.on(channel, listener);
  return () => {
    const current = _listenerRegistry.get(channel);
    if (current === listener) {
      ipcRenderer.removeListener(channel, listener);
      _listenerRegistry.delete(channel);
    }
  };
}

function unregisterSingleListener(channel) {
  const existing = _listenerRegistry.get(channel);
  if (existing) {
    ipcRenderer.removeListener(channel, existing);
    _listenerRegistry.delete(channel);
  }
}

// ──────────────────────────────────────────────────────────
// Gemini API (하위 호환용)
// AI 제공자를 Gemini로 고정하던 구버전 코드와의 호환을 위해 남겨둔다.
// 신규 코드는 아래 aiAPI를 사용한다.
// ──────────────────────────────────────────────────────────
contextBridge.exposeInMainWorld("geminiAPI", {
  // 가사를 AI로 분리해서 슬라이드 배열로 반환
  splitLyrics: (lyrics) => ipcRenderer.invoke("gemini:split-lyrics", lyrics),
  // 가사를 분리하면서 지정한 언어(en/ja)로 번역도 함께 반환
  splitLyricsWithTranslations: (lyrics, options) =>
    ipcRenderer.invoke("ai:split-lyrics-with-translations", lyrics, options)
});

// ──────────────────────────────────────────────────────────
// AI API 라우터
// 설정에서 선택한 AI 제공자(Gemini / OpenAI / Claude)로
// 자동으로 요청을 전달한다.
// ──────────────────────────────────────────────────────────
contextBridge.exposeInMainWorld("aiAPI", {
  // 가사 → 슬라이드 배열 변환 (번역 없음)
  splitLyrics: (lyrics, opts) => ipcRenderer.invoke("ai:split-lyrics", lyrics, opts),
  // 가사 → 슬라이드 배열 + 번역 텍스트박스 포함
  splitLyricsWithTranslations: (lyrics, options) =>
    ipcRenderer.invoke("ai:split-lyrics-with-translations", lyrics, options),
  // 한국어/영어/일본어를 동시에 슬라이드로 분할
  // genEn/genJa가 true이면 입력이 없어도 AI가 번역 생성
  splitMultiLang: (kr, en, ja, genEn, genJa, maxLines) =>
    ipcRenderer.invoke("ai:split-multilang", kr, en, ja, genEn, genJa, maxLines)
});

// ──────────────────────────────────────────────────────────
// 설정 API
// API 키, AI 제공자, 모델 등을 로컬 파일(settings.json)에 저장/불러오기
// ──────────────────────────────────────────────────────────
contextBridge.exposeInMainWorld("settingsAPI", {
  // 현재 저장된 설정 조회 (API 키 원문은 포함하지 않고 저장 여부만 반환)
  getSettings: () => ipcRenderer.invoke("settings:get"),
  // AI 제공자·모델·API 키 통합 저장
  setAISettings: (settings) => ipcRenderer.invoke("settings:set-ai-settings", settings),
  // 입력(또는 저장)된 API 키로 실제 호출을 1회 시도해 연결 가능 여부를 확인
  testAIKey: (data) => ipcRenderer.invoke("settings:test-ai-key", data),
  // 앱 버전 문자열 조회 (설정 모달 하단 표시용)
  getAppVersion: () => ipcRenderer.invoke("app:get-version"),
});

// ──────────────────────────────────────────────────────────
// Electron 창 제어 및 IPC 통신 API
// 메인 조작창(index.html)과 외부 송출 화면(screen.html)을
// 열고 닫거나 데이터를 주고받는다.
// ──────────────────────────────────────────────────────────
contextBridge.exposeInMainWorld("electronAPI", {
  // 알림·확인 창이 닫힌 뒤 입력칸에 글자가 안 써지는 문제(Windows Electron)를 막기 위해
  // 창의 키보드 포커스를 다시 잡아 달라고 요청한다.
  refocusWindow: () => ipcRenderer.send("app:refocus"),
  // 송출 화면 열기: 조작창이 없는 외부 모니터마다 하나씩 (외부 모니터가 없으면 현재 모니터)
  //   opts: { ids: 송출할 모니터 id 목록 (송출을 꺼 둔 모니터 빼기), start: [송출 시작] 버튼 }
  //   start 없이 부르면 송출 중일 때만 송출 창을 ids에 맞춘다 (모니터 연결, 화면별 송출 켜고 끄기)
  //   → { success, alreadyOpen, displays }
  openSecondScreen: (opts) => ipcRenderer.invoke("open-second-screen", opts),
  // 송출 화면 모두 닫기
  closeSecondScreen: () => ipcRenderer.invoke("close-second-screen"),
  // 송출할 수 있는 모니터 목록 → { displays: [{ id, label, w, h, internal, main, open }] }
  getOutputDisplays: () => ipcRenderer.invoke("output-displays:get"),
  // 모니터 연결·해제, 송출 창 열기·닫기 알림 (형식은 getOutputDisplays와 같음)
  onOutputDisplays: (cb) => registerSingleListener("output-displays", cb),

  // 현재 슬라이드 데이터를 송출 화면으로 전달 (두 이름 모두 동일 채널)
  // to: 그 송출 화면(모니터 id)에만 보낼 때 — 새로 열린 송출 화면에 지금 화면을 다시 보낼 때. 없으면 모든 송출 화면
  sendSlide: (data, to) => ipcRenderer.send("slide-update", data, to),
  sendSlideUpdate: (data, to) => ipcRenderer.send("slide-update", data, to),

  // 화면 블랙아웃(on=true) / 해제(on=false). to: 그 송출 화면에만 (없으면 모두)
  blankScreen: (on, to) => ipcRenderer.send("blank-screen", on, to),

  // 자동재생 진행 바 상태 전달 (action: start/stop/tick, secs: 남은 시간)
  sendProgressBar: (data) => ipcRenderer.send("progress-bar", data),

  // 송출 화면이 닫혔을 때 콜백 등록
  onSecondScreenClosed: (cb) =>
    registerSingleListener("second-screen-closed", cb, () => undefined),

  // 송출 화면 준비 완료: screen.html이 수신 준비를 마치면 알리고, 조작창은 그 송출 화면에 지금 화면을 다시 보낸다
  // (송출 창이 늦게 뜨면 열 때 보낸 첫 화면과 배경 주소를 놓치기 때문). 조작창은 { id: 그 송출 화면의 모니터 id }를 받는다
  sendScreenReady: () => ipcRenderer.send("screen-ready"),
  onScreenReady: (cb) =>
    registerSingleListener("screen-ready", cb),

  // 슬라이드 데이터 수신 콜백 등록 (screen.html에서 사용)
  onSlideUpdate: (cb) =>
    registerSingleListener("slide-update", cb),
  // 블랙아웃 상태 수신 콜백 등록
  onBlankScreen: (cb) =>
    registerSingleListener("blank-screen", cb),
  // 진행 바 상태 수신 콜백 등록
  onProgressBar: (cb) =>
    registerSingleListener("progress-bar", cb),
  removeSlideUpdateListener: () => unregisterSingleListener("slide-update"),
  removeBlankScreenListener: () => unregisterSingleListener("blank-screen"),
  removeProgressBarListener: () => unregisterSingleListener("progress-bar"),
  removeSecondScreenClosedListener: () => unregisterSingleListener("second-screen-closed"),

  // 앱 버전 문자열 조회 (설정 모달 하단 표시용)
  getAppVersion: () => ipcRenderer.invoke("app:get-version"),

  // 외부 URL 또는 시스템 설정 열기
  openExternal: (url) => ipcRenderer.invoke("shell:open-external", url),

  // 송출 화면에서 키 입력 시 메인 조작창으로 전달 (next/prev/toggleAuto 등)
  sendOutputControl: (action) => ipcRenderer.send("output-control", action),
  // 메인 조작창에서 output-control 이벤트 수신 콜백 등록
  onOutputControl: (callback) =>
    registerSingleListener("output-control", callback),
  removeOutputControlListener: () => unregisterSingleListener("output-control"),

  // 위치 마커 선: { visible, y } 형태로 송출 화면에 전달. to: 그 송출 화면에만 (없으면 모두)
  sendMarkerLine: (data, to) => ipcRenderer.send("marker-line", data, to),
  onMarkerLine: (cb) => registerSingleListener("marker-line", cb),
  removeMarkerLineListener: () => unregisterSingleListener("marker-line"),

  // 배경 밝기: 편집 창의 배경 컨트롤 → 송출 화면 배경(사진·영상)에 반영
  // v: 밝기(1 = 원래 밝기), dur: 바뀌는 시간(초, 없으면 바로)
  sendBgBrightness: (v, dur) => ipcRenderer.send("bg-brightness", { v, dur }),
  onBgBrightness: (cb) => registerSingleListener("bg-brightness", cb),
  removeBgBrightnessListener: () => unregisterSingleListener("bg-brightness"),

  // 화면 자르기: 편집 창의 프로젝터 설정 → 그 송출 화면 (송출 화면마다 따로)
  // id: 송출 화면의 모니터 id
  // crop: { t, r, b, l: 위·오른쪽·아래·왼쪽에서 자를 만큼(슬라이드 크기의 %), fit: 남은 곳에 슬라이드 전체를 줄여 넣기, z: 크기(%), x·y: 위치(%) }
  sendOutputCrop: (id, crop) => ipcRenderer.send("output-crop", id, crop),
  onOutputCrop: (cb) => registerSingleListener("output-crop", cb),
  removeOutputCropListener: () => unregisterSingleListener("output-crop"),

  // 전체화면 상태 변경 알림 (true=진입, false=해제)
  onWindowFullscreenChange: (cb) => registerSingleListener("window-fullscreen-change", cb),

  // 영상 재생 트리거: 편집 창에서 클릭 시 송출 화면의 영상도 재생
  sendVideoPlay: () => ipcRenderer.send("video:play"),
  onVideoPlay: (cb) => registerSingleListener("video:play", cb),
  removeVideoPlayListener: () => unregisterSingleListener("video:play"),

  // 영상 구간 이동: 편집 창의 진행 바에서 클릭/드래그 후 송출 화면도 동일 위치로 이동
  sendVideoSeek: (time) => ipcRenderer.send("video:seek", time),
  onVideoSeek: (cb) => registerSingleListener("video:seek", cb),
  removeVideoSeekListener: () => unregisterSingleListener("video:seek"),

  // 영상 일시정지: 편집 창에서 멈추면 송출 화면도 동일하게 정지
  sendVideoPause: () => ipcRenderer.send("video:pause"),
  onVideoPause: (cb) => registerSingleListener("video:pause", cb),
  removeVideoPauseListener: () => unregisterSingleListener("video:pause"),

  // 영상 싱크: 송출 화면 → 편집 창으로 현재 재생 위치/상태 보고 { mId, t, paused, at }
  sendVideoState: (state) => ipcRenderer.send("video:state", state),
  onVideoState: (cb) => registerSingleListener("video:state", cb),
  removeVideoStateListener: () => unregisterSingleListener("video:state"),

  // 가져온 미디어(영상) 바이너리를 임시파일로 저장하고 file:// URL을 받는다.
  // { data: ArrayBuffer, ext: 확장자 } → { ok, url }
  saveTempMedia: (payload) => ipcRenderer.invoke("media:save-temp", payload),

  // 곧 나올 영상 목록 [{ key, url }]을 보내 송출 화면이 앞의 몇 개만 미리 준비하게 한다. to: 그 송출 화면에만 (없으면 모두)
  sendPrewarm: (list, to) => ipcRenderer.send("prewarm-media", list, to),
  onPrewarmMedia: (cb) => registerSingleListener("prewarm-media", cb),
  removePrewarmMediaListener: () => unregisterSingleListener("prewarm-media"),
});

// ──────────────────────────────────────────────────────────
// PPTX 내보내기 / 가져오기 API
// ──────────────────────────────────────────────────────────

// 이미지 변환 진행률 콜백을 저장하는 내부 변수
let _pptImageProgressCb = null;
let _pptImageProgressListener = null;
let _pptImageChunkCb = null;
let _pptImageChunkListener = null;

// ──────────────────────────────────────────────────────────
// 프로젝트 번들 저장 / 열기 API
// ──────────────────────────────────────────────────────────
contextBridge.exposeInMainWorld("projectAPI", {
  saveBundle: (data) => ipcRenderer.invoke("project:save-bundle", data),
  // 현재 열려있는 파일에 덮어쓰기 저장 (dialog 없음)
  saveBundleToPath: (data) => ipcRenderer.invoke("project:save-bundle-to-path", data),
  // opts.keepCurrentPath: true면 현재 프로젝트 파일 경로를 유지 (프로젝트 삽입)
  openBundle: (opts) => ipcRenderer.invoke("project:open-bundle", opts),
  // 열기/새 프로젝트 전 저장 확인 → 'save' | 'discard' | 'cancel'
  confirmSaveBefore: (actionLabel) => ipcRenderer.invoke("project:confirm-save-before", actionLabel),
  // 새 프로젝트: 현재 프로젝트 파일 경로 초기화
  resetCurrentPath: () => ipcRenderer.invoke("project:reset-current-path"),
  // 현재 프로젝트 파일 경로/이름 조회
  getCurrentPath: () => ipcRenderer.invoke("project:get-current-path"),
});

// ──────────────────────────────────────────────────────────
// 앱 종료 제어 API (종료 전 저장 확인)
// ──────────────────────────────────────────────────────────
contextBridge.exposeInMainWorld("appAPI", {
  // 메인 프로세스가 "닫기 시도"를 알리면 콜백 실행
  onConfirmClose: (cb) => ipcRenderer.on("app-confirm-close", () => cb()),
  // 종료 시 저장 확인 대화상자 → 'save' | 'discard' | 'cancel'
  confirmSaveOnClose: () => ipcRenderer.invoke("app:confirm-save-on-close"),
  // 실제 종료 진행
  proceedClose: () => ipcRenderer.invoke("app:proceed-close"),
});

// ──────────────────────────────────────────────────────────
// 자동 저장 미디어 저장소 API
//   자동 저장(localStorage)에는 사진·영상 data URL 대신 짧은 참조(@media:id)만 넣고,
//   실제 데이터는 userData/autosave-media 폴더에 한 번만 저장한다.
//   같은 배경을 쓰는 슬라이드가 수백 장이어도 저장 용량이 늘지 않는다.
// ──────────────────────────────────────────────────────────
contextBridge.exposeInMainWorld("mediaStoreAPI", {
  // 시작 시 한 번: 참조 id 목록 → { id: dataURL } (동기)
  loadSync: (ids) => ipcRenderer.sendSync("media-store:load", ids),
  // 새 미디어 저장 (같은 id는 내용이 같으므로 한 번만 기록)
  put: (id, data) => ipcRenderer.send("media-store:put", { id, data }),
  // 현재 프로젝트가 쓰지 않는 미디어 파일 정리
  gc: (keepIds) => ipcRenderer.send("media-store:gc", keepIds),
});

// ──────────────────────────────────────────────────────────
// 배경 라이브러리 API
//   그룹 배경으로 넣었던 사진·영상을 보관해 두고 다시 고르거나 지운다.
// ──────────────────────────────────────────────────────────
contextBridge.exposeInMainWorld("bgLibraryAPI", {
  // 보관된 배경 목록 (최근 것 먼저)
  list: () => ipcRenderer.invoke("bg-library:list"),
  // 배경 추가 { name, type:'image'|'video', ext, data(ArrayBuffer 또는 이미지 data URL), thumb }
  add: (payload) => ipcRenderer.invoke("bg-library:add", payload),
  // 배경으로 쓸 URL 받기 (사진: data URL / 영상: 임시 사본 file://)
  use: (id) => ipcRenderer.invoke("bg-library:use", id),
  // 라이브러리에서 삭제
  remove: (id) => ipcRenderer.invoke("bg-library:remove", id),
  // 이름 바꾸기
  rename: (id, name) => ipcRenderer.invoke("bg-library:rename", id, name),
  // 영상 재생 구간 기억 (초, end 0 = 끝까지)
  setTrim: (id, start, end) => ipcRenderer.invoke("bg-library:trim", id, start, end),
});

// ──────────────────────────────────────────────────────────
// 시스템 폰트 API
// ──────────────────────────────────────────────────────────
contextBridge.exposeInMainWorld("fontsAPI", {
  listSystemFonts: () => ipcRenderer.invoke("fonts:list-system"),
});

contextBridge.exposeInMainWorld("pptxAPI", {
  // 현재 그룹 슬라이드를 .pptx 파일로 내보내기
  exportPPTX: (data) => ipcRenderer.invoke("pptx:export", data),
  // .pptx 파일을 앱 슬라이드로 가져오기 (텍스트/이미지 추출)
  importPPTX: () => ipcRenderer.invoke("pptx:import"),
  selectPPTXFile: () => ipcRenderer.invoke("pptx:select-file"),
  // .pptx 파일의 각 슬라이드를 PNG 이미지로 변환해 가져오기 (Electron 렌더링)
  importAsImagesPPTX: () => ipcRenderer.invoke("pptx:importAsImages"),
  // .pptx를 PowerPoint/LibreOffice로 실제 렌더링해 PNG로 가져오기 (원본 디자인 유지)
  renderToImages: (opts) => ipcRenderer.invoke("pptx:render-to-images", opts),
  // PowerPoint 자동화 권한 사전 확인 (macOS/Windows, 렌더링 전 미리 호출)
  checkPptPermission: () => ipcRenderer.invoke("pptx:check-ppt-permission"),
  // Windows: PowerPoint Trust Center 열기 (사용자가 보안 설정 직접 변경 가능)
  openPptTrustSettings: () => ipcRenderer.invoke("pptx:open-ppt-trust-settings"),
  // Windows: 지정 PPTX를 PowerPoint에서 눈에 보이게 열기 (Zone.Identifier 제거 포함)
  launchInPowerPoint: (filePath) => ipcRenderer.invoke("pptx:launch-in-powerpoint", filePath),
  // Windows: 실행 중인 PowerPoint에 연결해 PNG로 내보내기
  exportFromRunningPpt: (opts) => ipcRenderer.invoke("pptx:export-from-running-ppt", opts),
  // Windows: 실행 중인 PowerPoint에 권한 요청 후 활성 프레젠테이션을 PNG로 변환
  requestPptAccessAndExport: (opts) => ipcRenderer.invoke("pptx:request-ppt-access-and-export", opts),

  // 이미지 변환 진행률 수신 콜백 등록
  // 변환 중 { current: 현재 슬라이드 번호, total: 전체 수 } 형태로 수신
  onImageProgress: (cb) => {
    _pptImageProgressCb = cb;
    if (_pptImageProgressListener) {
      ipcRenderer.removeListener("pptx:imageProgress", _pptImageProgressListener);
    }
    _pptImageProgressListener = (_, data) => {
      if (_pptImageProgressCb) _pptImageProgressCb(data);
    };
    ipcRenderer.on("pptx:imageProgress", _pptImageProgressListener);
  },
  // 이미지 변환 진행률 수신 콜백 해제
  removeImageProgress: () => {
    _pptImageProgressCb = null;
    if (_pptImageProgressListener) {
      ipcRenderer.removeListener("pptx:imageProgress", _pptImageProgressListener);
      _pptImageProgressListener = null;
    }
  },
  onImageChunk: (cb) => {
    _pptImageChunkCb = cb;
    if (_pptImageChunkListener) {
      ipcRenderer.removeListener("pptx:imageChunk", _pptImageChunkListener);
    }
    _pptImageChunkListener = (_, data) => {
      if (_pptImageChunkCb) _pptImageChunkCb(data);
    };
    ipcRenderer.on("pptx:imageChunk", _pptImageChunkListener);
  },
  removeImageChunk: () => {
    _pptImageChunkCb = null;
    if (_pptImageChunkListener) {
      ipcRenderer.removeListener("pptx:imageChunk", _pptImageChunkListener);
      _pptImageChunkListener = null;
    }
  },
});
