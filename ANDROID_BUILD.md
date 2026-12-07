# HOP Android (Tauri v2) 빌드 가이드

이 프로젝트는 오픈소스 한글 편집기 **HOP**을 **Tauri v2 Android (네이티브 Rust `rhwp` 엔진 포함)** 방식으로 APK 빌드할 수 있도록 패치한 버전입니다.

## 적용된 주요 패치 내역
- `apps/desktop/src-tauri/Cargo.toml`: 데스크톱 전용 플러그인(`single-instance`, `updater`, `window-state`, `open`)을 비모바일 타깃(`cfg(not(any(target_os = "android", target_os = "ios")))`)으로 분리
- `apps/desktop/src-tauri/src/lib.rs`: `#[cfg_attr(mobile, tauri::mobile_entry_point)]` 추가 및 데스크톱 전용 메뉴/다중 창/업데이터 분기 처리
- `apps/desktop/src-tauri/src/windows.rs`, `updates.rs`, `commands.rs`: Android 단일 창·모바일 스텁 및 `desktop_platform() -> "android"` 지원 추가
- `apps/desktop/src-tauri/src/font_catalog.rs`: Android 시스템 폰트 경로(`/system/fonts`) 스캔 추가
- `apps/desktop/src-tauri/capabilities/`: `default.json`(공통)과 `desktop.json`(데스크톱 전용) 분리
- `apps/desktop/src-tauri/tauri.android.conf.json`: Android 전용 오버레이 설정 (`minSdkVersion: 24`)
- `scripts/patch-android-manifest.mjs`: `.hwp` / `.hwpx` / `.docx` 파일 열기 Intent Filter 자동 주입 (이전에 HWP만 등록된 manifest에는 DOCX MIME을 덧붙이고, 최근 문서 캐시는 `.docx` 확장자를 유지)
- `.github/workflows/hop-android.yml`: GitHub Actions 자동 APK 빌드 워크플로

---

## 방법 1: GitHub Actions로 무료 자동 APK 빌드 (권장)
로컬에 Android SDK/NDK나 Rust를 설치할 필요가 없습니다.

1. GitHub에 새 저장소(Repository)를 생성합니다.
2. 이 압축 파일의 내용을 해당 저장소에 업로드(Push)합니다.
   ```bash
   git init
   git add .
   git commit -m "HOP Tauri v2 Android port"
   git branch -M main
   git remote add origin https://github.com/<본인계정>/<저장소이름>.git
   git push -u origin main
   ```
3. GitHub 저장소 상단의 **Actions** 탭 → **HOP Android APK Build** 워크플로를 선택합니다.
4. **Run workflow** 버튼을 누르고 `build_mode`(`debug` 권장 또는 `release`)와 `target`(`aarch64`, 대부분의 최신 스마트폰)을 선택해 실행합니다.
   - `third_party/rhwp` 서브모듈은 워크플로가 `config/rhwp-upstream.json`에 기록된 커밋(`v0.9.0`)으로 자동 클론합니다.
5. 빌드가 완료되면 하단 **Artifacts**에서 `.apk` 파일을 다운로드하여 스마트폰에 설치합니다.

---

## 방법 2: 로컬 PC에서 직접 빌드 (Linux / Windows / macOS)
사전 준비: Node.js 24+, pnpm, Rust 1.93.1 + `aarch64-linux-android` 타깃, Java 17, Android SDK & NDK 27

```bash
# 1. rhwp 서브모듈 클론
git clone https://github.com/edwardkim/rhwp.git third_party/rhwp
git -C third_party/rhwp checkout c9095c5f67632e6721e800ccc7fb43ea49d26682

# 2. 의존성 설치 및 프론트엔드 빌드
pnpm install
pnpm run build:studio

# 3. Tauri Android 초기화 및 매니페스트 패치
pnpm run android:init
node scripts/patch-android-manifest.mjs

# 4. APK 빌드 (디버그 APK - 바로 설치 가능)
pnpm run android:build:debug
```

생성된 APK 위치:
`apps/desktop/src-tauri/gen/android/app/build/outputs/apk/universal/debug/` (또는 `arm64/debug/`)
