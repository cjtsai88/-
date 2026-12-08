# =============================================================================
# 日期    : 20261202 CJ TSAI 
# 目的    : 肯品檢異常紀錄自動分類系統
#           上傳圖片自動擷取文字並分類為「機種」、「問題點說明」、「對應」、「圖片」，
#           支援自動存檔、依機種／日期／狀態查詢與匯出品質會議討論 Excel。
#
#================================================================
#  宏肯品檢異常紀錄自動分類系統 — Z 槽部署與使用說明
#================================================================
#【一、部署方式】
#1. 將本壓縮檔內的所有檔案解壓縮，並直接複製到：
#  Z:\品技部共用區\宏肯品檢異常紀錄自動分類系統
#
#   資料夾內應包含以下檔案：
#   - app.py             （主程式，已設定自動儲存至程式所在目錄）
#   - 啟動系統.bat       （日常一鍵啟動捷徑，雙擊即可開啟網頁介面）
#   - 安裝必要套件.bat   （新電腦首次使用前，雙擊自動安裝所需套件）
#   - requirements.txt   （套件清單）
#   - 使用說明.txt       （本說明檔）

#【二、日常啟動】
#- 直接雙擊「啟動系統.bat」，程式會自動切換到 Z 槽該資料夾並開啟瀏覽器。
#- 關閉黑色的命令提示字元視窗即可結束系統。
#【三、注意事項】
#1. 首次使用之電腦若出現「偵測不到 Python 或 Streamlit」，請先安裝 Python
#   並雙擊「安裝必要套件.bat」。
#2. 存檔（saved_qc_records）與 OCR 模型（ocr_models）會自動建立在
#   app.py 所在的同一層資料夾內。
#   執行 python -m streamlit run app.py 啟動程式
#3. 若品技部多人同時開啟 Z 槽同一份程式並進行寫入，請避免同一時間儲存
#   或刪除同一筆紀錄，以免發生檔案鎖定或覆蓋。
# ======================================================================

import io
import json
import os
import re
import sys
import uuid
from datetime import datetime
from pathlib import Path
import streamlit as st
import streamlit.components.v1 as components
from PIL import Image
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ---------------------------------------------------------
# 固定資料夾路徑設定（以程式所在資料夾為基準，支援 Z:\ 網路磁碟與本機）
# ---------------------------------------------------------
if getattr(sys, "frozen", False):
    APP_BASE_DIR = Path(sys.executable).resolve().parent
else:
    APP_BASE_DIR = Path(__file__).resolve().parent

STORAGE_DIR = APP_BASE_DIR / "saved_qc_records"
IMAGES_DIR = STORAGE_DIR / "images"
RECORDS_FILE = STORAGE_DIR / "records.json"

OCR_MODELS_DIR = APP_BASE_DIR / "ocr_models"
try:
    OCR_MODELS_DIR.mkdir(parents=True, exist_ok=True)
    os.environ.setdefault("EASYOCR_MODULE_PATH", str(OCR_MODELS_DIR))
except OSError:
    pass

# ---------------------------------------------------------
# 網頁基本設定
# ---------------------------------------------------------
st.set_page_config(
    page_title="宏肯品檢異常紀錄自動分類系統",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ---------------------------------------------------------
# 全域樣式
# ---------------------------------------------------------
st.markdown(
    """
    <style>
    header[data-testid="stHeader"] {
        height: 2.4rem !important;
        min-height: 2.4rem !important;
        background: rgba(255, 255, 255, 0.85) !important;
        backdrop-filter: blur(6px);
    }

    .block-container {
        padding-top: 2.3rem !important;
    }

    h1 {
        padding-top: 0.1rem !important;
        margin-top: 0 !important;
        margin-bottom: 0.25rem !important;
        line-height: 1.25 !important;
    }

    div[data-testid="stColumn"],
    div[data-testid="stVerticalBlock"],
    div[data-testid="stHorizontalBlock"],
    div[data-testid="stElementContainer"] {
        overflow: visible !important;
    }

    div[data-testid="stTextArea"] {
        display: flex !important;
        flex-direction: column !important;
        resize: both !important;
        overflow: hidden !important;
        width: 100%;
        min-width: 420px !important;
        max-width: 90vw !important;
        height: 111px;
        min-height: 76px !important;
        max-height: 75vh !important;
        background-color: #ffffff !important;
        border: 1px solid #cbd5e1 !important;
        border-radius: 8px !important;
        padding: 6px 8px 10px 8px !important;
        box-sizing: border-box !important;
        position: relative !important;
        z-index: 40 !important;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.06) !important;
    }

    div[data-testid="stTextArea"]:hover,
    div[data-testid="stTextArea"]:focus-within {
        z-index: 80 !important;
        border-color: #2563eb !important;
        box-shadow: 0 6px 20px rgba(37, 99, 235, 0.16) !important;
    }

    div[data-testid="stTextArea"] > label {
        flex: 0 0 auto !important;
        margin-bottom: 4px !important;
    }

    div[data-testid="stTextArea"] > div,
    div[data-testid="stTextArea"] [data-baseweb="textarea"],
    div[data-baseweb="base-input"] {
        flex: 1 1 auto !important;
        display: flex !important;
        flex-direction: column !important;
        width: 100% !important;
        height: 100% !important;
        min-height: 0 !important;
    }

    div[data-testid="stTextArea"] textarea {
        flex: 1 1 auto !important;
        resize: none !important;
        width: 100% !important;
        height: 100% !important;
        min-height: 0 !important;
        overflow-y: auto !important;
    }

    @media (max-width: 768px) {
        .block-container {
            padding-top: 2.5rem !important;
            padding-left: 0.85rem !important;
            padding-right: 0.85rem !important;
            padding-bottom: 3rem !important;
        }

        h1 {
            font-size: 1.45rem !important;
            line-height: 1.3 !important;
        }

        h2, h3 {
            font-size: 1.15rem !important;
        }

        div[data-testid="stTextArea"] {
            resize: vertical !important;
            width: 100% !important;
            min-width: 100% !important;
            max-width: 100% !important;
            height: auto !important;
            min-height: 92px !important;
            max-height: 65vh !important;
            box-shadow: 0 1px 4px rgba(15, 23, 42, 0.05) !important;
        }

        div[data-testid="stTextArea"] textarea {
            min-height: 72px !important;
            font-size: 16px !important;
        }

        input, select, textarea {
            font-size: 16px !important;
        }

        button[kind="primary"],
        button[kind="secondary"],
        .stDownloadButton > button {
            min-height: 42px !important;
        }
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ---------------------------------------------------------
# 注入前端互動腳本
# ---------------------------------------------------------
def enable_interactive_enhancements():
    components.html(
        """
        <script>
        (function() {
            const parentWin = window.parent;
            const parentDoc = parentWin.document;

            if (!parentWin.__qcPageZoomFactor) {
                parentWin.__qcPageZoomFactor = 1.0;
            }

            const applyPageZoomToImages = () => {
                const factor = parentWin.__qcPageZoomFactor || 1.0;
                const imgs = parentDoc.querySelectorAll('[data-testid="stImage"] img');
                imgs.forEach(img => {
                    if (!img.dataset.zoomHinted) {
                        img.dataset.zoomHinted = 'true';
                        img.style.cursor = 'zoom-in';
                        img.title = '雙擊可放大檢視；按 Ctrl+滾輪 可隨畫面同步縮放';
                    }
                    const rect = img.getBoundingClientRect();
                    const currentWidth = parseFloat(img.style.width || '0');
                    if (!img.dataset.baseWidth && rect.width > 0) {
                        img.dataset.baseWidth = String(rect.width / factor);
                    } else if (factor === 1.0 && rect.width > 0 && Math.abs(rect.width - currentWidth) > 2) {
                        img.dataset.baseWidth = String(rect.width);
                    }
                    const baseW = parseFloat(img.dataset.baseWidth || '0');
                    if (baseW > 0) {
                        const targetW = Math.max(24, Math.round(baseW * factor));
                        img.style.width = `${targetW}px`;
                        img.style.maxWidth = 'none';
                        img.style.height = 'auto';
                    } else {
                        img.style.zoom = String(factor);
                    }
                });
            };

            parentWin.__qcApplyPageZoomToImages = applyPageZoomToImages;

            if (!parentDoc.body.dataset.qcCtrlWheelBound) {
                parentDoc.body.dataset.qcCtrlWheelBound = 'true';

                parentDoc.addEventListener('wheel', function(e) {
                    const lbOverlay = parentDoc.getElementById('qc-img-lightbox-overlay');
                    if (lbOverlay && lbOverlay.style.display === 'flex') {
                        return;
                    }
                    if (e.ctrlKey || e.metaKey) {
                        const step = 1.1;
                        const current = parentWin.__qcPageZoomFactor || 1.0;
                        const next = e.deltaY < 0
                            ? Math.min(current * step, 3.0)
                            : Math.max(current / step, 0.5);
                        parentWin.__qcPageZoomFactor = Number(next.toFixed(4));
                        setTimeout(applyPageZoomToImages, 20);
                    }
                }, { passive: true });

                parentDoc.addEventListener('keydown', function(e) {
                    if ((e.ctrlKey || e.metaKey) && (e.key === '0' || e.key === '1')) {
                        parentWin.__qcPageZoomFactor = 1.0;
                        setTimeout(applyPageZoomToImages, 20);
                    }
                });
            }

            const oldOverlay = parentDoc.getElementById('qc-img-lightbox-overlay');
            if (oldOverlay && !oldOverlay.dataset.wheelZoomReady) {
                oldOverlay.remove();
            }

            let overlay = parentDoc.getElementById('qc-img-lightbox-overlay');
            if (!overlay) {
                overlay = parentDoc.createElement('div');
                overlay.id = 'qc-img-lightbox-overlay';
                overlay.dataset.wheelZoomReady = 'true';
                overlay.style.cssText = `
                    display: none;
                    position: fixed;
                    inset: 0;
                    z-index: 999999;
                    background: rgba(0, 0, 0, 0.88);
                    justify-content: center;
                    align-items: center;
                    cursor: zoom-out;
                    overflow: hidden;
                    user-select: none;
                    touch-action: none;
                `;

                const zoomBadge = parentDoc.createElement('div');
                zoomBadge.id = 'qc-img-zoom-badge';
                zoomBadge.textContent = '100%';
                zoomBadge.style.cssText = `
                    position: fixed;
                    top: 18px;
                    left: 18px;
                    z-index: 1000000;
                    background: rgba(255, 255, 255, 0.18);
                    color: #ffffff;
                    border: 1px solid rgba(255, 255, 255, 0.35);
                    border-radius: 16px;
                    padding: 5px 14px;
                    font-size: 14px;
                    font-weight: 600;
                    pointer-events: none;
                `;

                const closeBtn = parentDoc.createElement('button');
                closeBtn.innerHTML = '✕';
                closeBtn.title = '關閉放大檢視 (Esc)';
                closeBtn.style.cssText = `
                    position: fixed;
                    top: 14px;
                    right: 18px;
                    z-index: 1000000;
                    background: rgba(255, 255, 255, 0.22);
                    color: #ffffff;
                    border: 1px solid rgba(255, 255, 255, 0.45);
                    border-radius: 50%;
                    width: 44px;
                    height: 44px;
                    font-size: 20px;
                    line-height: 1;
                    cursor: pointer;
                `;

                const bigImg = parentDoc.createElement('img');
                bigImg.id = 'qc-img-lightbox-img';
                bigImg.draggable = false;
                bigImg.style.cssText = `
                    max-width: 92vw;
                    max-height: 86vh;
                    object-fit: contain;
                    border-radius: 8px;
                    box-shadow: 0 12px 40px rgba(0, 0, 0, 0.65);
                    background: #ffffff;
                    cursor: grab;
                    transform-origin: center center;
                    transition: transform 0.06s ease-out;
                    touch-action: none;
                `;

                const hintText = parentDoc.createElement('div');
                hintText.textContent = '雙擊切換 100%/200% ｜ 滾輪縮放 ｜ 拖曳移動 ｜ 點擊空白處關閉';
                hintText.style.cssText = `
                    position: fixed;
                    bottom: 14px;
                    left: 50%;
                    transform: translateX(-50%);
                    color: rgba(255, 255, 255, 0.88);
                    font-size: 12px;
                    background: rgba(0, 0, 0, 0.6);
                    padding: 6px 14px;
                    border-radius: 14px;
                    pointer-events: none;
                    max-width: 92vw;
                    text-align: center;
                `;

                let scale = 1;
                let translateX = 0;
                let translateY = 0;
                let isDragging = false;
                let dragStartX = 0;
                let dragStartY = 0;
                let hasMoved = false;
                let lastTapTime = 0;

                const updateTransform = () => {
                    bigImg.style.transform = `translate(${translateX}px, ${translateY}px) scale(${scale})`;
                    zoomBadge.textContent = `${Math.round(scale * 100)}%`;
                };

                const resetZoom = () => {
                    scale = 1;
                    translateX = 0;
                    translateY = 0;
                    bigImg.style.transition = 'transform 0.15s ease-out';
                    updateTransform();
                };

                const toggleDoubleZoom = () => {
                    if (scale > 1.05) {
                        resetZoom();
                    } else {
                        scale = 2.0;
                        translateX = 0;
                        translateY = 0;
                        bigImg.style.transition = 'transform 0.15s ease-out';
                        updateTransform();
                    }
                };

                overlay.resetLightboxZoom = resetZoom;

                overlay.addEventListener('wheel', function(e) {
                    e.preventDefault();
                    e.stopPropagation();
                    bigImg.style.transition = 'transform 0.05s ease-out';

                    const zoomFactor = e.deltaY < 0 ? 1.15 : 1 / 1.15;
                    const nextScale = Math.min(Math.max(scale * zoomFactor, 0.5), 5.0);

                    if (nextScale === 1) {
                        translateX = 0;
                        translateY = 0;
                    }
                    scale = nextScale;
                    updateTransform();
                }, { passive: false });

                bigImg.addEventListener('mousedown', function(e) {
                    if (e.button !== 0) return;
                    e.preventDefault();
                    e.stopPropagation();
                    isDragging = true;
                    hasMoved = false;
                    dragStartX = e.clientX - translateX;
                    dragStartY = e.clientY - translateY;
                    bigImg.style.cursor = 'grabbing';
                    bigImg.style.transition = 'none';
                });

                parentDoc.addEventListener('mousemove', function(e) {
                    if (!isDragging) return;
                    hasMoved = true;
                    translateX = e.clientX - dragStartX;
                    translateY = e.clientY - dragStartY;
                    updateTransform();
                });

                parentDoc.addEventListener('mouseup', function() {
                    if (!isDragging) return;
                    isDragging = false;
                    bigImg.style.cursor = 'grab';
                });

                bigImg.addEventListener('touchstart', function(e) {
                    if (e.touches.length === 1) {
                        const now = Date.now();
                        if (now - lastTapTime < 320) {
                            e.preventDefault();
                            toggleDoubleZoom();
                            lastTapTime = 0;
                            return;
                        }
                        lastTapTime = now;
                        isDragging = true;
                        hasMoved = false;
                        dragStartX = e.touches[0].clientX - translateX;
                        dragStartY = e.touches[0].clientY - translateY;
                        bigImg.style.transition = 'none';
                    }
                }, { passive: false });

                bigImg.addEventListener('touchmove', function(e) {
                    if (!isDragging || e.touches.length !== 1) return;
                    e.preventDefault();
                    hasMoved = true;
                    translateX = e.touches[0].clientX - dragStartX;
                    translateY = e.touches[0].clientY - dragStartY;
                    updateTransform();
                }, { passive: false });

                bigImg.addEventListener('touchend', function() {
                    isDragging = false;
                });

                bigImg.addEventListener('dblclick', function(e) {
                    e.stopPropagation();
                    toggleDoubleZoom();
                });

                bigImg.addEventListener('click', function(e) {
                    e.stopPropagation();
                });

                const hideOverlay = () => {
                    overlay.style.display = 'none';
                    bigImg.src = '';
                    resetZoom();
                };

                overlay.addEventListener('click', function() {
                    if (!hasMoved) {
                        hideOverlay();
                    }
                    hasMoved = false;
                });

                closeBtn.addEventListener('click', function(e) {
                    e.stopPropagation();
                    hideOverlay();
                });

                parentDoc.addEventListener('keydown', function(e) {
                    if (e.key === 'Escape' && overlay.style.display === 'flex') {
                        hideOverlay();
                    }
                });

                overlay.appendChild(zoomBadge);
                overlay.appendChild(closeBtn);
                overlay.appendChild(bigImg);
                overlay.appendChild(hintText);
                parentDoc.body.appendChild(overlay);
            }

            if (!parentDoc.body.dataset.qcDblClickBound) {
                parentDoc.body.dataset.qcDblClickBound = 'true';
                const openLightbox = (src) => {
                    const lbOverlay = parentDoc.getElementById('qc-img-lightbox-overlay');
                    const lbImg = parentDoc.getElementById('qc-img-lightbox-img');
                    if (lbOverlay && lbImg && src) {
                        if (typeof lbOverlay.resetLightboxZoom === 'function') {
                            lbOverlay.resetLightboxZoom();
                        }
                        lbImg.src = src;
                        lbOverlay.style.display = 'flex';
                    }
                };

                parentDoc.addEventListener('dblclick', function(e) {
                    const target = e.target;
                    if (target && target.tagName === 'IMG' && target.closest('[data-testid="stImage"]')) {
                        openLightbox(target.src);
                    }
                });

                let lastThumbTap = 0;
                parentDoc.addEventListener('touchend', function(e) {
                    const target = e.target;
                    if (target && target.tagName === 'IMG' && target.closest('[data-testid="stImage"]')) {
                        const now = Date.now();
                        if (now - lastThumbTap < 320) {
                            e.preventDefault();
                            openLightbox(target.src);
                            lastThumbTap = 0;
                        } else {
                            lastThumbTap = now;
                        }
                    }
                }, { passive: false });
            }

            applyPageZoomToImages();
            setInterval(applyPageZoomToImages, 500);
        })();
        </script>
        """,
        height=0,
        width=0,
    )


# ---------------------------------------------------------
# 狀態、檢查類別與時間排序輔助函式
# ---------------------------------------------------------
def normalize_status(rec):
    st_val = str(rec.get("status") or "").strip()
    if st_val in ("未結案", "已結案"):
        return st_val
    if "include_in_meeting" in rec:
        return "未結案" if bool(rec.get("include_in_meeting")) else "已結案"
    return "未結案"


def get_check_type(rec):
    val = str(rec.get("check_type") or "").strip()
    if val in ("進貨檢查", "巡迴檢查"):
        return val
    raw_list = rec.get("check_types")
    if isinstance(raw_list, (list, tuple)):
        for item in raw_list:
            s = str(item).strip()
            if s in ("進貨檢查", "巡迴檢查"):
                return s
    return "未指定"


def _parse_created_at_timestamp(rec):
    raw = str(rec.get("created_at") or "").strip()
    if not raw:
        return None
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y/%m/%d %H:%M:%S", "%Y/%m/%d %H:%M", "%Y-%m-%d", "%Y/%m/%d"):
        try:
            return datetime.strptime(raw, fmt).timestamp()
        except ValueError:
            continue
    return None


def sort_records_newest_first(records):
    indexed = list(enumerate(records))

    def sort_key(pair):
        orig_idx, rec = pair
        ts = _parse_created_at_timestamp(rec)
        if ts is not None:
            return (1, ts, -orig_idx)
        paths = rec.get("image_paths") or []
        for p in paths:
            if p and os.path.exists(p):
                try:
                    return (0, os.path.getmtime(p), -orig_idx)
                except OSError:
                    pass
        return (0, float("-inf"), -orig_idx)

    indexed.sort(key=sort_key, reverse=True)
    return [rec for _, rec in indexed]


# ---------------------------------------------------------
# 本機持久化儲存與載入函式
# ---------------------------------------------------------
def ensure_storage_dirs():
    IMAGES_DIR.mkdir(parents=True, exist_ok=True)


def save_records_to_disk(records):
    ensure_storage_dirs()
    serialized = []
    active_image_paths = set()

    for rec in records:
        rec_id = rec.get("id") or uuid.uuid4().hex
        rec["id"] = rec_id
        created_at = rec.get("created_at") or datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        rec["created_at"] = created_at
        status_val = normalize_status(rec)
        rec["status"] = status_val
        check_val = get_check_type(rec)
        rec["check_type"] = check_val

        saved_paths = []
        existing_paths = rec.get("image_paths", [])
        images = rec.get("images", [])

        for idx, im in enumerate(images):
            if idx < len(existing_paths) and existing_paths[idx] and os.path.exists(existing_paths[idx]):
                rel_path = existing_paths[idx]
            else:
                img_filename = f"{rec_id}_{idx}_{uuid.uuid4().hex[:6]}.png"
                img_filepath = IMAGES_DIR / img_filename
                im.convert("RGB").save(img_filepath, format="PNG")
                rel_path = str(img_filepath)

            saved_paths.append(rel_path)
            active_image_paths.add(os.path.abspath(rel_path))

        rec["image_paths"] = saved_paths
        serialized.append(
            {
                "id": rec_id,
                "model": rec.get("model", ""),
                "desc": rec.get("desc", ""),
                "action": rec.get("action", ""),
                "status": status_val,
                "check_type": check_val,
                "created_at": created_at,
                "image_paths": saved_paths,
            }
        )

    with open(RECORDS_FILE, "w", encoding="utf-8") as f:
        json.dump(serialized, f, ensure_ascii=False, indent=2)

    for existing_file in IMAGES_DIR.glob("*"):
        if existing_file.is_file() and os.path.abspath(existing_file) not in active_image_paths:
            try:
                existing_file.unlink()
            except OSError:
                pass


def load_records_from_disk():
    ensure_storage_dirs()
    if not RECORDS_FILE.exists():
        return []

    try:
        with open(RECORDS_FILE, "r", encoding="utf-8") as f:
            raw_list = json.load(f)
    except (json.JSONDecodeError, OSError):
        return []

    loaded_records = []
    for item in raw_list:
        pil_images = []
        valid_paths = []
        for p in item.get("image_paths", []):
            if p and os.path.exists(p):
                try:
                    with Image.open(p) as opened_im:
                        pil_images.append(opened_im.convert("RGB").copy())
                    valid_paths.append(p)
                except OSError:
                    pass

        fallback_time = ""
        if valid_paths and os.path.exists(valid_paths[0]):
            fallback_time = datetime.fromtimestamp(os.path.getmtime(valid_paths[0])).strftime("%Y-%m-%d %H:%M:%S")

        loaded_records.append(
            {
                "id": item.get("id", uuid.uuid4().hex),
                "model": item.get("model", "未命名機種"),
                "desc": item.get("desc", ""),
                "action": item.get("action", ""),
                "status": normalize_status(item),
                "check_type": get_check_type(item),
                "created_at": item.get("created_at") or fallback_time,
                "images": pil_images,
                "image_paths": valid_paths,
            }
        )
    return loaded_records


# ---------------------------------------------------------
# 載入 OCR 引擎與文字分類規則
# ---------------------------------------------------------
@st.cache_resource
def load_ocr_reader():
    try:
        import easyocr
        return easyocr.Reader(["ch_tra", "en"], gpu=False), "easyocr"
    except ImportError:
        pass
    try:
        from rapidocr_onnxruntime import RapidOCR
        return RapidOCR(), "rapidocr"
    except ImportError:
        pass
    return None, None


def extract_text_from_image(pil_img):
    """擷取圖片文字並分類為「機種」與「問題點說明」：
    - 支援逗號、頓號、句點、斜線、管線等分隔字元拆解
    - 符合「手把AFB6」、「AFB6」、「50100」、「85100-BBA2-Y00」等機種／料號格式者歸入「機種」
    - 其餘異常描述（如「打點錯亂重複」、「未打點」、「前叉鎖偏」、「不良」、「焊道偏」）歸入「問題點說明」
    """
    reader, engine_name = load_ocr_reader()
    if reader is None:
        return [], "", ""

    import numpy as np
    img_np = np.array(pil_img.convert("RGB"))

    raw_lines = []
    if engine_name == "easyocr":
        results = reader.readtext(img_np, detail=0)
        raw_lines = [str(t).strip() for t in results if str(t).strip()]
    elif engine_name == "rapidocr":
        results, _ = reader(img_np)
        if results:
            raw_lines = [str(item[1]).strip() for item in results if str(item[1]).strip()]

    tokens = []
    for line in raw_lines:
        parts = re.split(r"[,，、。．/／|｜;；]+", line)
        for p in parts:
            cleaned = p.strip(" .。，、|/\\")
            if cleaned:
                tokens.append(cleaned)

    model_candidates = []
    desc_candidates = []

    model_pattern = re.compile(
        r"^(?:手把\s*[A-Za-z0-9\-]+|[A-Za-z]{1,}[A-Za-z0-9\-]*\d+|\d{3,}[A-Za-z0-9\-]*)$",
        re.IGNORECASE,
    )
    ignore_tokens = {"ng", "%", "ok", "na", "n/a"}

    for item in tokens:
        if item.lower() in ignore_tokens:
            continue
        if len(item) <= 1 and not item.isalnum():
            continue

        if model_pattern.match(item):
            model_candidates.append(item)
        else:
            desc_candidates.append(item)

    model_str = " / ".join(dict.fromkeys(model_candidates))
    desc_str = " / ".join(dict.fromkeys(desc_candidates))
    return raw_lines, model_str, desc_str


# ---------------------------------------------------------
# 初始化 Session State
# ---------------------------------------------------------
if "all_saved_records" not in st.session_state:
    st.session_state.all_saved_records = load_records_from_disk()

if "preview_ids" not in st.session_state:
    st.session_state.preview_ids = [
        r["id"] for r in st.session_state.all_saved_records if normalize_status(r) == "未結案"
    ]

if "include_closed_in_preview" not in st.session_state:
    st.session_state.include_closed_in_preview = False

if "uploader_key" not in st.session_state:
    st.session_state.uploader_key = 0

if "last_added_msg" not in st.session_state:
    st.session_state.last_added_msg = ""

if "editing_record_id" not in st.session_state:
    st.session_state.editing_record_id = None

if "confirm_delete_id" not in st.session_state:
    st.session_state.confirm_delete_id = None

if "active_query" not in st.session_state:
    st.session_state.active_query = {
        "is_active": False,
        "model": "全部機種",
        "status": "全部狀態",
        "date_mode": "全部日期",
        "single_date": None,
        "date_start": None,
        "date_end": None,
        "keyword": "",
    }


# ---------------------------------------------------------
# 圖片處理與 Excel 產生函式
# ---------------------------------------------------------
def split_image_top_bottom(pil_img):
    w, h = pil_img.size
    top = pil_img.crop((0, 0, w, int(h * 0.495)))
    bottom = pil_img.crop((0, int(h * 0.505), w, h))
    return [top, bottom]


def _set_range_border(ws, min_col, min_row, max_col, max_row, border_style):
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            ws.cell(row=r, column=c).border = border_style


def _write_meeting_sheet(ws, sheet_title, records):
    col_widths = {
        "A": 16,
        "B": 16,
        "C": 18,
        "D": 18,
        "E": 18,
        "F": 18,
        "G": 18,
    }
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width

    title_font = Font(name="Microsoft JhengHei", size=16, bold=True, color="0F172A")
    meta_font = Font(name="Microsoft JhengHei", size=11, bold=True, color="0F172A")
    section_hdr_font = Font(name="Microsoft JhengHei", size=11, bold=True, color="0F172A")
    body_font = Font(name="Microsoft JhengHei", size=11, color="1F2937")

    meta_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")

    thin_side = Side(style="thin", color="000000")
    med_side = Side(style="medium", color="000000")
    grid_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    items = []
    for rec in records:
        ca = str(rec.get("created_at") or "").strip()
        d_part = ca[:10] if len(ca) >= 10 else ca
        items.append(
            {
                "date": d_part,
                "model": (rec.get("model") or "").strip(),
                "desc": (rec.get("desc") or "").strip(),
                "action": (rec.get("action") or "").strip(),
            }
        )

    ws.merge_cells("A1:G1")
    ws.row_dimensions[1].height = 34
    c_title = ws["A1"]
    c_title.value = f"品質會議討論記錄（{sheet_title}）"
    c_title.font = title_font
    c_title.alignment = Alignment(horizontal="center", vertical="center")
    _set_range_border(ws, 1, 1, 7, 1, grid_border)

    ws.row_dimensions[2].height = 26
    ws.merge_cells("A2:C2")
    ws.merge_cells("D2:E2")
    ws.merge_cells("F2:G2")

    ws["A2"] = "會議日期："
    ws["D2"] = "主持人："
    ws["F2"] = "記錄："

    for coord in ("A2", "D2", "F2"):
        ws[coord].font = meta_font
        ws[coord].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws[coord].fill = meta_fill
    _set_range_border(ws, 1, 2, 7, 2, grid_border)

    ws.row_dimensions[3].height = 28
    ws.merge_cells("A3:G3")
    ws["A3"] = "出席人員："
    ws["A3"].font = meta_font
    ws["A3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    _set_range_border(ws, 1, 3, 7, 3, grid_border)

    current_row = 4
    for idx, item in enumerate(items, start=1):
        hdr_row = current_row
        ws.row_dimensions[hdr_row].height = 26
        ws.merge_cells(start_row=hdr_row, start_column=3, end_row=hdr_row, end_column=7)

        c_no_hdr = ws.cell(row=hdr_row, column=1, value="No.")
        c_dt_hdr = ws.cell(row=hdr_row, column=2, value="通報日期")
        c_md_hdr = ws.cell(row=hdr_row, column=3, value="部品編號")

        c_no_hdr.font = section_hdr_font
        c_dt_hdr.font = section_hdr_font
        c_md_hdr.font = section_hdr_font

        c_no_hdr.alignment = Alignment(horizontal="center", vertical="center")
        c_dt_hdr.alignment = Alignment(horizontal="center", vertical="center")
        c_md_hdr.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        _set_range_border(ws, 1, hdr_row, 7, hdr_row, grid_border)

        val_row = hdr_row + 1
        ws.row_dimensions[val_row].height = 28
        ws.merge_cells(start_row=val_row, start_column=3, end_row=val_row, end_column=7)

        c_no = ws.cell(row=val_row, column=1, value=idx)
        c_dt = ws.cell(row=val_row, column=2, value=item["date"])
        c_md = ws.cell(row=val_row, column=3, value=item["model"])

        c_no.font = body_font
        c_dt.font = body_font
        c_md.font = meta_font
        c_no.alignment = Alignment(horizontal="center", vertical="center")
        c_dt.alignment = Alignment(horizontal="center", vertical="center")
        c_md.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
        _set_range_border(ws, 1, val_row, 7, val_row, grid_border)

        desc_row = val_row + 1
        ws.merge_cells(start_row=desc_row, start_column=2, end_row=desc_row, end_column=7)
        ws.row_dimensions[desc_row].height = 24

        c_desc_lbl = ws.cell(row=desc_row, column=1, value="問題點說明：")
        c_desc_lbl.font = section_hdr_font
        c_desc_lbl.alignment = Alignment(horizontal="center", vertical="center")

        single_line_desc = " ".join(item["desc"].splitlines()).strip()
        c_desc_val = ws.cell(row=desc_row, column=2, value=single_line_desc)
        c_desc_val.font = body_font
        c_desc_val.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        _set_range_border(ws, 1, desc_row, 7, desc_row, grid_border)

        act_row = desc_row + 1
        ws.merge_cells(start_row=act_row, start_column=2, end_row=act_row, end_column=7)

        c_act_lbl = ws.cell(row=act_row, column=1, value="對策/結案：")
        c_act_lbl.font = section_hdr_font
        c_act_lbl.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        act_lines = max(1, (len(item["action"]) // 42) + item["action"].count("\n") + 1)
        ws.row_dimensions[act_row].height = max(44, act_lines * 20 + 14)

        c_act_val = ws.cell(row=act_row, column=2, value=item["action"])
        c_act_val.font = body_font
        c_act_val.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
        _set_range_border(ws, 1, act_row, 7, act_row, grid_border)

        current_row = act_row + 1

    last_row = max(3, current_row - 1)
    for r in range(1, last_row + 1):
        left_cell = ws.cell(row=r, column=1)
        right_cell = ws.cell(row=r, column=7)
        left_cell.border = Border(
            left=med_side,
            right=left_cell.border.right,
            top=med_side if r == 1 else left_cell.border.top,
            bottom=med_side if r == last_row else left_cell.border.bottom,
        )
        right_cell.border = Border(
            left=right_cell.border.left,
            right=med_side,
            top=med_side if r == 1 else right_cell.border.top,
            bottom=med_side if r == last_row else right_cell.border.bottom,
        )
    for c in range(1, 8):
        top_c = ws.cell(row=1, column=c)
        bot_c = ws.cell(row=last_row, column=c)
        top_c.border = Border(
            left=top_c.border.left,
            right=top_c.border.right,
            top=med_side,
            bottom=top_c.border.bottom,
        )
        bot_c.border = Border(
            left=bot_c.border.left,
            right=bot_c.border.right,
            top=bot_c.border.top,
            bottom=med_side,
        )

    margin_1cm_inch = 1.0 / 2.54
    ws.page_margins.top = margin_1cm_inch
    ws.page_margins.bottom = margin_1cm_inch
    ws.page_margins.left = margin_1cm_inch
    ws.page_margins.right = margin_1cm_inch
    ws.page_margins.header = 0.0
    ws.page_margins.footer = 0.0

    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def generate_excel_bytes(records):
    wb = openpyxl.Workbook()
    default_ws = wb.active

    incoming_recs = [r for r in records if get_check_type(r) == "進貨檢查"]
    patrol_recs = [r for r in records if get_check_type(r) == "巡迴檢查"]
    other_recs = [r for r in records if get_check_type(r) == "未指定"]

    sheets = [
        ("進貨檢查", incoming_recs),
        ("巡迴檢查", patrol_recs),
    ]
    if other_recs:
        sheets.append(("未指定", other_recs))

    for idx, (sheet_name, recs) in enumerate(sheets):
        ws = default_ws if idx == 0 else wb.create_sheet(title=sheet_name)
        ws.title = sheet_name
        _write_meeting_sheet(ws, sheet_name, recs)

    out_buf = io.BytesIO()
    wb.save(out_buf)
    out_buf.seek(0)
    return out_buf


def clear_preview_list():
    st.session_state.preview_ids = []
    st.session_state.include_closed_in_preview = False
    st.session_state.editing_record_id = None
    st.session_state.confirm_delete_id = None
    st.session_state.active_query = {
        "is_active": False,
        "model": "全部機種",
        "status": "全部狀態",
        "date_mode": "全部日期",
        "single_date": None,
        "date_start": None,
        "date_end": None,
        "keyword": "",
    }
    for k in ["query_model", "query_status", "query_date_mode", "query_keyword", "query_single_date", "query_date_range"]:
        if k in st.session_state:
            del st.session_state[k]


def _cleanup_edit_session_keys(rec_id):
    for prefix in (
        "edit_inc_state_",
        "edit_pat_state_",
        "edit_uploader_",
        "edit_split_",
    ):
        st.session_state.pop(f"{prefix}{rec_id}", None)
    for k in list(st.session_state.keys()):
        if k.startswith(f"edit_del_img_{rec_id}_"):
            st.session_state.pop(k, None)


def _render_status_selector_and_actions(rec, is_editing, is_confirming_del):
    rec_id = rec["id"]
    current_status = normalize_status(rec)
    current_check_type = get_check_type(rec)
    is_open = current_status == "未結案"
    is_closed = current_status == "已結案"

    st.markdown(f"**檢查：{current_check_type}**")

    st.markdown("**狀態**")
    chk_open = st.checkbox(
        "未結案",
        value=is_open,
        key=f"st_open_{rec_id}_{current_status}_{int(is_editing)}",
    )
    chk_closed = st.checkbox(
        "已結案",
        value=is_closed,
        key=f"st_closed_{rec_id}_{current_status}_{int(is_editing)}",
    )

    new_status = None
    if chk_closed and not is_closed:
        new_status = "已結案"
    elif chk_open and not is_open:
        new_status = "未結案"
    elif chk_open and chk_closed:
        new_status = "已結案" if not is_closed else "未結案"
    elif not chk_open and not chk_closed:
        new_status = "已結案" if is_open else "未結案"

    if new_status is not None and new_status != current_status:
        for target_r in st.session_state.all_saved_records:
            if target_r.get("id") == rec_id:
                target_r["status"] = new_status
                break
        if new_status == "已結案" and not st.session_state.include_closed_in_preview and not st.session_state.active_query.get("is_active"):
            st.session_state.preview_ids = [
                pid for pid in st.session_state.preview_ids if pid != rec_id
            ]
            if st.session_state.editing_record_id == rec_id:
                _cleanup_edit_session_keys(rec_id)
                st.session_state.editing_record_id = None
            if st.session_state.confirm_delete_id == rec_id:
                st.session_state.confirm_delete_id = None
        elif new_status == "未結案":
            if rec_id not in st.session_state.preview_ids:
                st.session_state.preview_ids.append(rec_id)
        save_records_to_disk(st.session_state.all_saved_records)
        st.rerun()

    if not is_editing:
        if st.button(
            "✏️ 修改",
            key=f"edit_{rec_id}",
            use_container_width=True,
            help="修改此筆紀錄的日期、檢查類別、機種、問題點說明、對應或相片",
        ):
            st.session_state.confirm_delete_id = None
            st.session_state.editing_record_id = rec_id
            st.rerun()

    if st.button(
        "移出預覽",
        key=f"hide_{rec_id}",
        use_container_width=True,
        help="僅從預覽列表移除，保留本機存檔",
    ):
        if st.session_state.confirm_delete_id == rec_id:
            st.session_state.confirm_delete_id = None
        st.session_state.preview_ids = [
            pid for pid in st.session_state.preview_ids if pid != rec_id
        ]
        st.rerun()

    if not is_confirming_del:
        if st.button(
            "永久刪除",
            key=f"req_del_{rec_id}_{int(is_editing)}",
            use_container_width=True,
            help="從本機固定資料夾永久刪除此筆紀錄",
        ):
            st.session_state.confirm_delete_id = rec_id
            st.rerun()
    else:
        st.caption("⚠️ 確定永久刪除？")
        if st.button(
            "✅ 確認刪除",
            key=f"do_del_{rec_id}_{int(is_editing)}",
            type="primary",
            use_container_width=True,
        ):
            st.session_state.all_saved_records = [
                r for r in st.session_state.all_saved_records if r.get("id") != rec_id
            ]
            st.session_state.preview_ids = [
                pid for pid in st.session_state.preview_ids if pid != rec_id
            ]
            st.session_state.confirm_delete_id = None
            if st.session_state.editing_record_id == rec_id:
                _cleanup_edit_session_keys(rec_id)
                st.session_state.editing_record_id = None
            save_records_to_disk(st.session_state.all_saved_records)
            st.rerun()
        if st.button(
            "取消刪除",
            key=f"cancel_del_{rec_id}_{int(is_editing)}",
            use_container_width=True,
        ):
            st.session_state.confirm_delete_id = None
            st.rerun()


# ---------------------------------------------------------
# 網頁介面 UI
# ---------------------------------------------------------
enable_interactive_enhancements()

st.title("📋 宏肯品檢異常紀錄自動分類系統")
st.caption("上傳圖片自動擷取文字並分類為「機種」、「問題點說明」、「對應」、「圖片」，支援自動存檔、依機種／日期／狀態查詢與匯出品質會議討論 Excel。")

reader, _ = load_ocr_reader()
if reader is None:
    st.warning("⚠️ 尚未安裝 OCR 套件，目前僅可手動輸入文字。若需自動擷取圖片文字，請執行：`python -m pip install easyocr`")

# ---------------------------------------------------------
# 1️⃣ 分類設定、加入表格與上傳相片
# ---------------------------------------------------------
st.subheader("1️⃣ 異常紀錄分類與上傳相片")

u_key = st.session_state.uploader_key
model_input_key = f"model_inp_{u_key}"
desc_input_key = f"desc_inp_{u_key}"
ocr_sig_key = f"ocr_sig_{u_key}"
autosplit_key = f"autosplit_{u_key}"
uploader_widget_key = f"uploader_{u_key}"

cached_uploads = st.session_state.get(f"cached_uploads_{u_key}", [])
cached_split = bool(st.session_state.get(f"cached_split_{u_key}", False))

all_raw_texts = []
processed_images = []

if cached_uploads:
    current_sig = tuple(
        (item["name"], item["size"], cached_split) for item in cached_uploads
    )
    models_found = []
    descs_found = []

    for item in cached_uploads:
        im = Image.open(io.BytesIO(item["bytes"])).convert("RGB")
        if cached_split:
            processed_images.extend(split_image_top_bottom(im))
        else:
            processed_images.append(im)

        raw_lines, m_str, d_str = extract_text_from_image(im)
        all_raw_texts.extend(raw_lines)
        if m_str:
            models_found.extend([x.strip() for x in m_str.split("/") if x.strip()])
        if d_str:
            descs_found.extend([x.strip() for x in d_str.split("/") if x.strip()])

    detected_model = " / ".join(dict.fromkeys(models_found))
    detected_desc = " / ".join(dict.fromkeys(descs_found))

    if st.session_state.get(ocr_sig_key) != current_sig:
        st.session_state[ocr_sig_key] = current_sig
        st.session_state[model_input_key] = detected_model
        st.session_state[desc_input_key] = detected_desc
else:
    st.session_state.pop(ocr_sig_key, None)

if model_input_key not in st.session_state:
    st.session_state[model_input_key] = ""
if desc_input_key not in st.session_state:
    st.session_state[desc_input_key] = ""

st.markdown("**上傳相片：**")
uploaded_files = st.file_uploader(
    "請選擇要上傳的異常圖片（支援多張同時上傳）",
    type=["png", "jpg", "jpeg", "webp"],
    accept_multiple_files=True,
    key=uploader_widget_key,
)
auto_split = st.checkbox(
    "若上傳的是「上下兩格拼接圖」，自動裁切為兩張圖",
    value=False,
    key=autosplit_key,
)

new_uploads_payload = []
if uploaded_files:
    for f in uploaded_files:
        f.seek(0)
        new_uploads_payload.append({
            "name": f.name,
            "size": f.size,
            "bytes": f.read(),
        })

prev_uploads_payload = st.session_state.get(f"cached_uploads_{u_key}", [])
prev_split_val = bool(st.session_state.get(f"cached_split_{u_key}", False))

uploads_changed = (
    [(x["name"], x["size"]) for x in new_uploads_payload]
    != [(x["name"], x["size"]) for x in prev_uploads_payload]
) or (bool(auto_split) != prev_split_val)

if uploads_changed:
    if new_uploads_payload:
        st.session_state[f"cached_uploads_{u_key}"] = new_uploads_payload
    else:
        st.session_state.pop(f"cached_uploads_{u_key}", None)
    st.session_state[f"cached_split_{u_key}"] = bool(auto_split)
    st.rerun()

st.markdown("**確認或微調自動分類結果：**")

state_key_inc = f"new_inc_state_{u_key}"
state_key_pat = f"new_pat_state_{u_key}"
if state_key_inc not in st.session_state:
    st.session_state[state_key_inc] = False
if state_key_pat not in st.session_state:
    st.session_state[state_key_pat] = False


def _on_new_check_change(changed_which: str):
    k_inc = f"new_inc_state_{st.session_state.uploader_key}"
    k_pat = f"new_pat_state_{st.session_state.uploader_key}"
    if changed_which == "inc" and st.session_state[k_inc]:
        st.session_state[k_pat] = False
    elif changed_which == "pat" and st.session_state[k_pat]:
        st.session_state[k_inc] = False


c_chk1, c_chk2, _ = st.columns([1.2, 1.2, 4.6])
with c_chk1:
    st.checkbox("進貨檢查", key=state_key_inc, on_change=_on_new_check_change, args=("inc",))
with c_chk2:
    st.checkbox("巡迴檢查", key=state_key_pat, on_change=_on_new_check_change, args=("pat",))

chk_incoming = st.session_state[state_key_inc]
chk_patrol = st.session_state[state_key_pat]

col1, col2 = st.columns([1, 2])
with col1:
    model_input = st.text_input(
        "機種",
        placeholder="例如：85100-BBA2-Y00",
        key=model_input_key,
    )
with col2:
    desc_input = st.text_input(
        "問題點說明",
        placeholder="例如：未打點 / 打點錯亂重複",
        key=desc_input_key,
    )

if st.button("➕ 確認分類並加入表格", type="primary"):
    selected_check = None
    if chk_incoming and not chk_patrol:
        selected_check = "進貨檢查"
    elif chk_patrol and not chk_incoming:
        selected_check = "巡迴檢查"

    current_model_val = st.session_state.get(model_input_key, model_input).strip()
    current_desc_val = st.session_state.get(desc_input_key, desc_input).strip()

    if not selected_check:
        st.warning("⚠️ 請勾選「進貨檢查」或「巡迴檢查」（只能勾選一項，且至少勾選一項）！")
    elif not current_model_val and not current_desc_val and not processed_images:
        st.warning("請先上傳圖片或輸入內容。")
    else:
        new_record = {
            "id": uuid.uuid4().hex,
            "model": current_model_val or "未命名機種",
            "desc": current_desc_val,
            "action": "",
            "status": "未結案",
            "check_type": selected_check,
            "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "images": processed_images,
            "image_paths": [],
        }
        st.session_state.all_saved_records.append(new_record)
        save_records_to_disk(st.session_state.all_saved_records)
        st.session_state.preview_ids.append(new_record["id"])
        st.session_state.active_query["is_active"] = False

        st.session_state.pop(f"cached_uploads_{u_key}", None)
        st.session_state.pop(f"cached_split_{u_key}", None)
        st.session_state.uploader_key += 1
        st.session_state.last_added_msg = f"已成功歸類（{selected_check}）、加入預覽並存檔至固定資料夾：{new_record['model']}"
        st.rerun()

if st.session_state.last_added_msg:
    st.success(st.session_state.last_added_msg)
    st.session_state.last_added_msg = ""

if processed_images:
    st.markdown("**圖片預覽（雙擊可放大，按 Ctrl+滾輪 可隨畫面縮放）：**")
    prev_cols = st.columns(8)
    for idx, im in enumerate(processed_images):
        with prev_cols[idx % 8]:
            st.image(im, use_container_width=True)

if all_raw_texts:
    st.info(f"🔍 **圖片擷取到的原始文字：** {' | '.join(all_raw_texts)}")
elif cached_uploads:
    st.warning("⚠️ 已上傳圖片，但 OCR 未擷取到任何文字（可檢查字體大小、反光或手動輸入）。")

# ---------------------------------------------------------
# 2️⃣ 已分類清單預覽與歷史查詢
# ---------------------------------------------------------
st.divider()
title_col, btn_col = st.columns([4, 1.3])
with title_col:
    st.subheader("2️⃣ 已分類紀錄預覽")
with btn_col:
    st.write("")
    if st.button(
        "🗑️ 清空所列出資料",
        key="clear_preview_main_btn",
        use_container_width=True,
        help="僅清空下方預覽列表，不會刪除本機固定資料夾內的歷史紀錄",
    ):
        clear_preview_list()
        st.rerun()

if not st.session_state.all_saved_records:
    st.info("目前尚無任何歷史資料，請先在上方填寫或上傳相片並點擊「確認分類並加入表格」。")
else:
    q_col1, q_col2, q_col3, q_col4, q_col5 = st.columns([1.3, 1.1, 1.2, 1.8, 0.8])

    unique_models = ["全部機種"] + list(
        dict.fromkeys((r.get("model") or "未命名機種").strip() for r in st.session_state.all_saved_records)
    )

    with q_col1:
        selected_model_input = st.selectbox("🔎 依機種查詢", options=unique_models, key="query_model")

    with q_col2:
        selected_status_input = st.selectbox(
            "📌 狀態查詢",
            options=["全部狀態", "未結案", "已結案"],
            key="query_status",
        )

    with q_col3:
        date_filter_mode_input = st.selectbox(
            "📅 日期查詢模式",
            options=["全部日期", "指定日期", "日期區間"],
            key="query_date_mode",
        )

    with q_col4:
        search_keyword_input = (
            st.text_input(
                "🔤 關鍵字查詢（日期 / 機種 / 檢查類別 / 問題點說明 / 對應 / 狀態）",
                placeholder="輸入關鍵字後按右側「查詢」...",
                key="query_keyword",
            )
            .strip()
            .lower()
        )

    target_single_date_input = None
    target_date_start_input = None
    target_date_end_input = None

    available_dates = []
    for r in st.session_state.all_saved_records:
        ca = str(r.get("created_at", "")).strip()
        if len(ca) >= 10:
            try:
                available_dates.append(datetime.strptime(ca[:10], "%Y-%m-%d").date())
            except ValueError:
                pass

    default_date = max(available_dates) if available_dates else datetime.now().date()
    min_date = min(available_dates) if available_dates else default_date
    max_date = max(available_dates) if available_dates else default_date

    if date_filter_mode_input == "指定日期":
        target_single_date_input = st.date_input(
            "選擇查詢日期",
            value=default_date,
            key="query_single_date",
        )
    elif date_filter_mode_input == "日期區間":
        date_range = st.date_input(
            "選擇查詢起訖日期（開始日期 ~ 結束日期）",
            value=(min_date, max_date),
            key="query_date_range",
        )
        if isinstance(date_range, (tuple, list)):
            if len(date_range) == 2:
                target_date_start_input, target_date_end_input = date_range[0], date_range[1]
            elif len(date_range) == 1:
                target_date_start_input = target_date_end_input = date_range[0]
        else:
            target_date_start_input = target_date_end_input = date_range

    with q_col5:
        st.write("")
        st.write("")
        if st.button("🔍 查詢", key="execute_query_btn", type="primary", use_container_width=True):
            st.session_state.editing_record_id = None
            st.session_state.confirm_delete_id = None
            st.session_state.active_query = {
                "is_active": True,
                "model": selected_model_input,
                "status": selected_status_input,
                "date_mode": date_filter_mode_input,
                "single_date": target_single_date_input,
                "date_start": target_date_start_input,
                "date_end": target_date_end_input,
                "keyword": search_keyword_input,
            }
            st.rerun()

    aq = st.session_state.active_query
    if aq.get("is_active"):
        source_records = st.session_state.all_saved_records
        displayed_records = []

        for rec in source_records:
            rec_model = (rec.get("model") or "未命名機種").strip()
            rec_desc = (rec.get("desc") or "").strip()
            rec_action = (rec.get("action") or "").strip()
            rec_status = normalize_status(rec)
            rec_check = get_check_type(rec)
            rec_created = str(rec.get("created_at") or "").strip()

            if aq["model"] != "全部機種" and rec_model != aq["model"]:
                continue

            if aq.get("status", "全部狀態") != "全部狀態" and rec_status != aq["status"]:
                continue

            if aq["date_mode"] != "全部日期":
                rec_date_obj = None
                if len(rec_created) >= 10:
                    try:
                        rec_date_obj = datetime.strptime(rec_created[:10], "%Y-%m-%d").date()
                    except ValueError:
                        rec_date_obj = None

                if rec_date_obj is None:
                    continue

                if aq["date_mode"] == "指定日期" and aq["single_date"]:
                    if rec_date_obj != aq["single_date"]:
                        continue
                elif aq["date_mode"] == "日期區間" and aq["date_start"] and aq["date_end"]:
                    start_d, end_d = min(aq["date_start"], aq["date_end"]), max(aq["date_start"], aq["date_end"])
                    if not (start_d <= rec_date_obj <= end_d):
                        continue

            if aq["keyword"]:
                searchable = f"{rec_created} {rec_model} {rec_check} {rec_desc} {rec_action} {rec_status}".lower()
                if aq["keyword"] not in searchable:
                    continue

            displayed_records.append(rec)

        displayed_records = sort_records_newest_first(displayed_records)
        st.caption(
            f"🔍 歷史資料庫查詢結果（狀態：{aq.get('status', '全部狀態')}，依日期時間最新排序）：共 {len(displayed_records)} 筆（本機總存檔 {len(st.session_state.all_saved_records)} 筆）"
        )
    else:
        preview_id_set = set(st.session_state.preview_ids)
        if st.session_state.include_closed_in_preview:
            displayed_records = [
                r for r in st.session_state.all_saved_records if r.get("id") in preview_id_set
            ]
            displayed_records = sort_records_newest_first(displayed_records)
            st.caption(f"📋 目前預覽列表（含已結案，依日期時間最新排序）：共 {len(displayed_records)} 筆（本機固定資料夾共保存 {len(st.session_state.all_saved_records)} 筆歷史紀錄）")
        else:
            displayed_records = [
                r
                for r in st.session_state.all_saved_records
                if r.get("id") in preview_id_set and normalize_status(r) == "未結案"
            ]
            displayed_records = sort_records_newest_first(displayed_records)
            st.caption(f"📋 目前預覽列表（未結案，依日期時間最新排序）：共 {len(displayed_records)} 筆（本機固定資料夾共保存 {len(st.session_state.all_saved_records)} 筆歷史紀錄）")

    if not displayed_records:
        if aq.get("is_active"):
            st.warning("在歷史紀錄中找不到符合目前查詢條件的資料，請調整條件後再按一次「🔍 查詢」。")
        else:
            st.info("目前預覽列表無符合顯示條件的項目。你可以直接在上方填寫或上傳相片，或設定上方條件後按「🔍 查詢」調閱歷史存檔。")
    else:
        hdr_date, hdr_model, hdr_desc, hdr_img, hdr_act = st.columns([3.6, 1.1, 1.7, 1.7, 1.0])
        with hdr_date:
            st.markdown("**📅 日期 / 🛠️ 對應**")
        with hdr_model:
            st.markdown("**🏷️ 機種**")
        with hdr_desc:
            st.markdown("**📝 問題點說明**")
        with hdr_img:
            st.markdown("**🖼️ 圖片（雙擊放大 / Ctrl+滾輪）**")
        with hdr_act:
            st.markdown("**⚙️ 操作**")

        for rec in displayed_records:
            rec_id = rec["id"]
            is_editing = st.session_state.editing_record_id == rec_id
            is_confirming_del = st.session_state.confirm_delete_id == rec_id
            created_str = str(rec.get("created_at") or "").strip()
            date_part = created_str[:10] if len(created_str) >= 10 else (created_str or "（無日期）")
            time_part = created_str[11:] if len(created_str) > 11 else ""
            rec_check_type = get_check_type(rec)

            with st.container(border=True):
                c_date, c_model, c_desc, c_img, c_act = st.columns([3.6, 1.1, 1.7, 1.7, 1.0])

                if is_editing:
                    ek_inc = f"edit_inc_state_{rec_id}"
                    ek_pat = f"edit_pat_state_{rec_id}"
                    if ek_inc not in st.session_state:
                        st.session_state[ek_inc] = (rec_check_type == "進貨檢查")
                    if ek_pat not in st.session_state:
                        st.session_state[ek_pat] = (rec_check_type == "巡迴檢查")

                    def _on_edit_check_change(changed_which: str, k_i=ek_inc, k_p=ek_pat):
                        if changed_which == "inc" and st.session_state[k_i]:
                            st.session_state[k_p] = False
                        elif changed_which == "pat" and st.session_state[k_p]:
                            st.session_state[k_i] = False

                    with c_date:
                        try:
                            init_date_val = datetime.strptime(date_part, "%Y-%m-%d").date()
                        except ValueError:
                            init_date_val = datetime.now().date()
                        edit_date_val = st.date_input(
                            "修改日期",
                            value=init_date_val,
                            key=f"edit_date_{rec_id}",
                            label_visibility="collapsed",
                        )
                        if time_part:
                            st.caption(time_part)
                        edit_action_val = st.text_area(
                            "對應",
                            value=rec.get("action") or "",
                            placeholder="輸入對應／處理方式...",
                            height=83,
                            key=f"edit_action_{rec_id}",
                            label_visibility="collapsed",
                        )

                    with c_model:
                        st.checkbox("進貨檢查", key=ek_inc, on_change=_on_edit_check_change, args=("inc",))
                        st.checkbox("巡迴檢查", key=ek_pat, on_change=_on_edit_check_change, args=("pat",))
                        edit_model_val = st.text_input(
                            "修改機種",
                            value=rec.get("model") or "",
                            key=f"edit_model_{rec_id}",
                            label_visibility="collapsed",
                        )

                    with c_desc:
                        edit_desc_val = st.text_area(
                            "修改問題點說明",
                            value=rec.get("desc") or "",
                            height=83,
                            key=f"edit_desc_{rec_id}",
                            label_visibility="collapsed",
                        )

                    with c_img:
                        existing_imgs = rec.get("images") or []
                        remove_flags = {}
                        if existing_imgs:
                            st.caption("現有圖片（勾選可移除）：")
                            img_cols = st.columns(min(len(existing_imgs), 3))
                            for i, im in enumerate(existing_imgs):
                                with img_cols[i % 3]:
                                    st.image(im, use_container_width=True)
                                    remove_flags[i] = st.checkbox(
                                        "移除",
                                        value=False,
                                        key=f"edit_del_img_{rec_id}_{i}",
                                    )
                        else:
                            st.caption("目前無圖片")

                        edit_uploaded_files = st.file_uploader(
                            "補傳相片（支援多張）",
                            type=["png", "jpg", "jpeg", "webp"],
                            accept_multiple_files=True,
                            key=f"edit_uploader_{rec_id}",
                        )
                        edit_auto_split = st.checkbox(
                            "拼接圖自動裁切為兩張",
                            value=False,
                            key=f"edit_split_{rec_id}",
                        )

                        newly_added_imgs = []
                        if edit_uploaded_files:
                            for uf in edit_uploaded_files:
                                uf.seek(0)
                                new_pil = Image.open(io.BytesIO(uf.read())).convert("RGB")
                                if edit_auto_split:
                                    newly_added_imgs.extend(split_image_top_bottom(new_pil))
                                else:
                                    newly_added_imgs.append(new_pil)

                        if newly_added_imgs:
                            st.caption(f"待新增相片預覽（{len(newly_added_imgs)} 張）：")
                            new_cols = st.columns(min(len(newly_added_imgs), 3))
                            for j, nim in enumerate(newly_added_imgs):
                                with new_cols[j % 3]:
                                    st.image(nim, use_container_width=True)

                    with c_act:
                        _render_status_selector_and_actions(rec, is_editing=True, is_confirming_del=is_confirming_del)

                        if st.button(
                            "💾 儲存",
                            key=f"save_edit_{rec_id}",
                            type="primary",
                            use_container_width=True,
                        ):
                            e_inc = st.session_state[ek_inc]
                            e_pat = st.session_state[ek_pat]
                            updated_check = "進貨檢查" if (e_inc and not e_pat) else ("巡迴檢查" if (e_pat and not e_inc) else None)
                            if not updated_check:
                                st.warning("⚠️ 請勾選「進貨檢查」或「巡迴檢查」（只能勾選一項，且至少勾選一項）！")
                            else:
                                new_date_str = edit_date_val.strftime("%Y-%m-%d")
                                new_created_at = f"{new_date_str} {time_part}".strip() if time_part else new_date_str
                                old_paths = rec.get("image_paths") or []
                                kept_imgs = []
                                kept_paths = []
                                for idx_img, orig_im in enumerate(existing_imgs):
                                    if not remove_flags.get(idx_img, False):
                                        kept_imgs.append(orig_im)
                                        kept_paths.append(old_paths[idx_img] if idx_img < len(old_paths) else "")

                                final_imgs = kept_imgs + newly_added_imgs
                                final_paths = kept_paths + [""] * len(newly_added_imgs)

                                for target_r in st.session_state.all_saved_records:
                                    if target_r.get("id") == rec_id:
                                        target_r["created_at"] = new_created_at
                                        target_r["check_type"] = updated_check
                                        target_r["model"] = edit_model_val.strip() or "未命名機種"
                                        target_r["desc"] = edit_desc_val.strip()
                                        target_r["action"] = edit_action_val.strip()
                                        target_r["images"] = final_imgs
                                        target_r["image_paths"] = final_paths
                                        break
                                save_records_to_disk(st.session_state.all_saved_records)
                                _cleanup_edit_session_keys(rec_id)
                                st.session_state.editing_record_id = None
                                st.rerun()

                        if st.button(
                            "取消",
                            key=f"cancel_edit_{rec_id}",
                            use_container_width=True,
                        ):
                            _cleanup_edit_session_keys(rec_id)
                            st.session_state.editing_record_id = None
                            st.rerun()
                else:
                    with c_date:
                        st.write(date_part)
                        if time_part:
                            st.caption(time_part)
                        quick_action_val = st.text_area(
                            "對應",
                            value=rec.get("action") or "",
                            placeholder="輸入對應／處理方式...",
                            height=83,
                            key=f"quick_action_{rec_id}",
                            label_visibility="collapsed",
                        )
                        if st.button(
                            "💾 儲存對應",
                            key=f"save_action_{rec_id}",
                            use_container_width=True,
                            help="將「對應」內容儲存至本機固定資料夾",
                        ):
                            for target_r in st.session_state.all_saved_records:
                                if target_r.get("id") == rec_id:
                                    target_r["action"] = quick_action_val.strip()
                                    break
                            save_records_to_disk(st.session_state.all_saved_records)
                            st.rerun()

                    with c_model:
                        st.write(rec.get("model") or "未命名機種")

                    with c_desc:
                        st.write(rec.get("desc") or "（無）")

                    with c_img:
                        imgs = rec.get("images") or []
                        if imgs:
                            img_cols = st.columns(min(len(imgs), 3))
                            for i, im in enumerate(imgs):
                                with img_cols[i % 3]:
                                    st.image(im, use_container_width=True)
                        else:
                            st.caption("無圖片")

                    with c_act:
                        _render_status_selector_and_actions(rec, is_editing=False, is_confirming_del=is_confirming_del)

        # ---------------------------------------------------------
        # 3️⃣ 下載 預覽的 品質會議討論 檔案
        # ---------------------------------------------------------
        st.divider()
        st.subheader("3️⃣ 下載 預覽的 品質會議討論 檔案")
        meeting_records = [
            r for r in displayed_records if normalize_status(r) == "未結案"
        ]
        if not meeting_records:
            st.warning("目前預覽清單中沒有「未結案」的紀錄。")
        else:
            excel_data = generate_excel_bytes(meeting_records)
            filename = f"品質會議討論_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
            st.download_button(
                label=f"📥 下載品質會議討論 Excel ({len(meeting_records)} 筆)",
                data=excel_data,
                file_name=filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )