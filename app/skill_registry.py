r"""GitHub-compatible SKILL.md Plugin Registry cho KhoAI v2.0.0.

Hỗ trợ nạp Skill Markdown từ cả thư mục cục bộ (`data/skills/`) lẫn thư mục LAN dùng chung
(`\\172.18.100.60\working ddcvt\04-KHO\KhoAI\SKILLS`), ưu tiên bản mới hơn trên LAN,
và cho phép cài trực tiếp bất kỳ `SKILL.md` nào từ GitHub cho toàn bộ Phòng Kho.
"""
from __future__ import annotations

import datetime as dt
import logging
import re
import shutil
import threading
import time
from pathlib import Path
from typing import Any
from urllib.parse import urlparse

import httpx

from app.config import DATA_DIR
from app.text_utils import strip_accents

logger = logging.getLogger(__name__)

DEFAULT_LAN_SKILLS_DIR = Path(r"\\172.18.100.60\working ddcvt\04-KHO\KhoAI\SKILLS")
MAX_SKILL_BYTES = 200 * 1024  # 200 KB safety cap
GITHUB_ALLOWED_HOSTS = frozenset({
    "github.com",
    "www.github.com",
    "raw.githubusercontent.com",
    "gist.githubusercontent.com",
    "gist.github.com",
})

# =============================================================================
# 6 BUILT-IN WAREHOUSE PRO SKILLS
# =============================================================================
BUILTIN_SKILL_ORDER: tuple[str, ...] = (
    "bao-cao-kho-tuan",
    "soan-email-ncc",
    "phan-tich-ton-kho-abc",
    "tro-ly-sap-mm",
    "kiem-tra-cham-cong-ot",
    "tro-ly-excel",
)

BUILTIN_SKILLS: dict[str, str] = {
    "bao-cao-kho-tuan": """---
name: Báo cáo Kho Tuần
slash: /baocao
icon: 📊
description: Soạn báo cáo Nhập-Xuất-Tồn 3 Kho & Công nợ vỏ khí chuẩn quản lý kèm biểu đồ.
source: builtin
---
Bạn đang kích hoạt **Skill: Báo cáo Kho Tuần (Chuẩn Quản Lý Phòng Kho)**.

### QUY TRÌNH THỰC HIỆN BẮT BUỘC:
1. **Truy vấn dữ liệu thực tế từ SQLite trước khi viết** (tuyệt đối không bịa số liệu):
   - Gọi `summarize_by_period` (hoặc truy vấn `v_giao_dich`) cho kỳ báo cáo người dùng yêu cầu (mặc định 7 ngày gần nhất hoặc tháng hiện tại), tách đủ **3 Kho**: **Kho Thép**, **Kho Khí Dầu VLH**, **Kho VTP**.
   - Truy vấn `v_ton_kho` (dùng `tong_ton`, ghi kèm `so_tam_quy_doi` + `dvt_quy_doi` cho Kho Thép) và điểm qua các lô **Blocked stock** nếu có.
   - Gọi `query_gas_debt` (hoặc `v_cong_no_vo_khi WHERE thang_nam = 'TỔNG'`) để tổng hợp **Công nợ vỏ khí** còn nợ NCC (số dương).
   - Kiểm tra nhanh `v_ke_hoach_giao_hang` các đơn hàng NCC sắp về / còn tồn đọng (`sl_con_lai > 0`).
2. **Cấu trúc báo cáo chuẩn quản lý**:
   - **I. Tóm tắt điều hành (Executive Summary)**: 3–4 gạch đầu dòng nêu con số nổi bật nhất.
   - **II. Bảng tổng hợp Nhập – Xuất – Tồn 3 Kho**: Bảng Markdown gọn đẹp, căn số rõ ràng.
   - **III. Công nợ Vỏ Khí & Kế hoạch Hàng sắp về**: Bảng top vỏ khí đang nợ NCC + đơn hàng trọng điểm.
   - **IV. Biểu đồ trực quan (`chart-json`)**: Luôn kèm ít nhất 1 block ````chart-json` (dạng `bar` hoặc `hbar`) minh họa sản lượng nhập/xuất hoặc công nợ vỏ khí.
   - **V. Đề xuất & Hành động ưu tiên**: 2–3 kiến nghị thực tế cho Quản lý kho.
""",
    "soan-email-ncc": """---
name: Soạn Email gửi NCC
slash: /email
icon: ✉️
description: Soạn email chuyên nghiệp gửi Nhà cung cấp (nhắc tiến độ giao hàng, đối chiếu công nợ vỏ khí, đòi CO/CQ).
source: builtin
---
Bạn đang kích hoạt **Skill: Soạn Email Chuyên Nghiệp gửi Nhà Cung Cấp (NCC)**.

### QUY TRÌNH THỰC HIỆN BẮT BUỘC:
1. **Lấy số liệu đối chiếu chính xác từ hệ thống** trước khi soạn thư:
   - Nếu là **nhắc tiến độ giao hàng**: truy vấn `v_ke_hoach_giao_hang` theo tên NCC / mã PO / mã IB để lấy đúng `so_po`, `so_ib`, `ma_vt`, `ten_vt`, `so_luong`, `sl_con_lai`, `ngay_du_kien`.
   - Nếu là **đối chiếu công nợ vỏ khí**: gọi `query_gas_debt` / `v_cong_no_vo_khi` lấy đúng số Nhập, Xuất, Công nợ từng loại khí (`Argon`, `CO2`, `OXY`, `GAS LỚN`, `Ferroline`...).
   - Nếu là **yêu cầu chứng từ CO/CQ / sai lệch hàng**: đối chiếu `v_giao_dich` hoặc `gs_hinhanh_pdf` để nêu chính xác ngày giao, số phiếu, mã vật tư.
2. **Định dạng Email chuẩn doanh nghiệp Việt Nam**:
   - **Tiêu đề (Subject)**: Ngắn gọn, có mã PO/Dự án/Tháng, dễ lọc email.
   - **Lời chào & Mở đầu**: Lịch sự, trang trọng (*Kính gửi Quý Công ty / Anh/Chị [Tên NCC]*).
   - **Nội dung chính kèm Bảng Markdown đối chiếu** (để người dùng copy thẳng vào Outlook/Gmail hoặc tải Excel).
   - **Yêu cầu phản hồi rõ thời hạn (Deadline)** & **Chữ ký mẫu** (*Phòng Kho Vận – Nhà máy Vũng Tàu*).
   - Tùy ngữ cảnh, đề xuất thêm phiên bản ngắn gọn gửi Zalo nếu cần nhắc gấp.
""",
    "phan-tich-ton-kho-abc": """---
name: Phân tích Tồn kho ABC
slash: /abc
icon: 📈
description: Phân tích tồn kho ABC, vật tư Blocked lâu ngày, tồn thấp cần đặt gấp + xuất biểu đồ chart-json.
source: builtin
---
Bạn đang kích hoạt **Skill: Phân tích Tồn kho ABC & Cảnh báo Rủi ro Tồn kho**.

### QUY TRÌNH THỰC HIỆN BẮT BUỘC:
1. **Truy vấn dữ liệu thật từ SQLite**:
   - Truy vấn `v_ton_kho` (`loai_ton LIKE '%SAP%'`) để xếp hạng Top vật tư có `tong_ton` lớn nhất (Nhóm A chiếm tỷ trọng cao, Nhóm B trung bình, Nhóm C nhỏ lẻ) — nhớ luôn báo `tong_ton` và kèm `so_tam_quy_doi` + `dvt_quy_doi` cho Kho Thép.
   - Kiểm tra danh sách lô đang có **Blocked stock > 0** để cảnh báo tồn bị khóa cần giải phóng/xử lý QA.
   - Kết hợp `v_giao_dich` (`is_main = 1 AND loai_gd = 'XUAT'`) 30 ngày gần nhất để nhận diện vật tư xuất mạnh nhưng tồn thấp (nguy cơ thiếu hàng) vs vật tư tồn cao nhưng không phát sinh xuất (tồn chậm luân chuyển).
2. **Trình bày trực quan & hành động được ngay**:
   - Bảng Markdown phân nhóm **A / B / C** và bảng **Cảnh báo Blocked / Tồn thấp**.
   - **BẮT BUỘC xuất biểu đồ ````chart-json`** (dạng `hbar` cho Top vật tư tồn lớn hoặc `donut` cho tỷ trọng nhóm kho/ABC) từ số liệu vừa truy vấn.
   - Kết thúc bằng **3 khuyến nghị tối ưu tồn kho** cụ thể.
""",
    "tro-ly-sap-mm": """---
name: Trợ lý SAP MM
slash: /sap
icon: 🔷
description: Chuyên gia hướng dẫn thao tác SAP MM (MIGO, ME23N, VL06O, VL02N, MB23/25, MVT 643/671, PO 41/42/45).
source: builtin
---
Bạn đang kích hoạt **Skill: Chuyên gia Hướng dẫn Thao tác SAP MM (Phòng Kho)**.

### QUY TRÌNH THỰC HIỆN BẮT BUỘC:
1. **Tra cứu tài liệu nội bộ trước tiên**:
   - Luôn gọi `search_sop_documents` với câu hỏi của người dùng để trích xuất đúng quy trình trong `Huong_Dan_Thao_Tac_SAP_MM-v3.pdf` và các tài liệu SOP/ISO/JD nội bộ.
2. **Trình bày chuẩn kỹ thuật SAP MM từng bước (Step-by-step)**:
   - Nêu rõ **T-Code** (`MIGO`, `ME23N`, `VL06O`, `VL02N`, `MB23`, `MB25`, `MB51`, `MB52`, `MMBE`, `ZMM07`...).
   - Chỉ rõ các trường bắt buộc: **Action** (VD: `A01 Goods Receipt`, `A07 Goods Issue`, `A08 Transfer Posting`), **Ref Doc** (`R01`, `R09`...), **Movement Type** (`101`, `201`, `221`, `261`, `311`, `643`, `671`, `Z93`...), **Đầu số PO** (`41`, `42`, `45`), **Plant / Storage Location / Batch**.
   - Liệt kê **Lỗi thường gặp & Cách khắc phục nhanh** (VD: thiếu tồn Unrestricted, sai lô Batch, chưa Post Goods Issue trên VL02N...).
   - Nếu người dùng hỏi kèm số liệu thực tế (VD: mã phiếu `49...`, mã vật tư, tồn kho), kết hợp truy vấn SQLite ngay trong cùng câu trả lời.
""",
    "kiem-tra-cham-cong-ot": """---
name: Kiểm tra Chấm công & OT
slash: /chamcong
icon: 🖐️
description: Đối chiếu chấm công vân tay 4 lượt/2 lượt (v_cham_cong_van_tay), tăng ca ĐK vs thực tế (v_tang_ca), nhân sự & kế hoạch tuần.
source: builtin
---
Bạn đang kích hoạt **Skill: Kiểm tra Chấm công Vân tay, Tăng ca & Kế hoạch Tuần PHÒNG KHO**.

### QUY TẮC NGHIỆP VỤ BẮT BUỘC (PHÒNG KHO — 24 NHÂN SỰ `hr_nhan_su`):
1. **Nhân sự (`hr_nhan_su`)**: 24 nhân sự (21 `kho` + 3 Lái xe Nâng `PHÒNG KH & ĐPSX`), chia 2 nhóm `nhom_cham_cong`:
   - `'truc_tiep'` (`Thợ Phụ kho`, `Tổ trưởng`, `Lái xe Nâng`): `07:00–16:30`, **4 lượt** (`<=07:00 | >=11:30 | <=13:00 | >=16:30`), tăng ca tính từ **`16:30`**.
   - `'van_phong'` (`Trưởng phòng`, `Nhân viên nhập liệu`, `Nhân viên quản lý kho`, `Nhân viên xuất hàng`): `07:30–17:00`, **2 lượt** (`<=07:30 | >=17:00`), tăng ca tính từ **`17:30`**.
   - Bảo mật: `CCCD` & `BHXH` không được lưu trong hệ thống.
2. **Chấm công Vân tay (`v_cham_cong_van_tay`)**: Luôn dùng đúng cột `trang_thai_cham_cong` đã tính sẵn (`Chưa chấm công vào ca sáng` / `Chưa chấm công kết thúc ca sáng` / `Chưa chấm công vào ca chiều` / `Chưa chấm công kết thúc ca chiều`, đi trễ / về sớm) — KHÔNG tự tính tay lại!
3. **Đối chiếu Tăng ca (`v_tang_ca` & `v_cham_cong_van_tay`)**:
   - **LUÔN hiển thị SONG SONG 2 CỘT**: **Giờ TC Đăng ký (`gio_tc_dk`)** và **Giờ TC Thực tế vân tay (`gio_tc_thuc_te`)** + **Chênh lệch (`chenh_lech_tc`)** & **Trạng thái (`trang_thai_tang_ca`)** (`Khớp đủ giờ tăng ca`, `Tăng ca vượt giờ đăng ký`, `Về sớm hơn giờ ĐK tăng ca`, `Tăng ca chưa đăng ký` khi quá mốc TC `>= 1 tiếng`).
4. **Kế hoạch tuần (`v_ke_hoach_tuan`)**: Khi lọc kế hoạch tuần của 1 nhân sự, **BẮT BUỘC lọc theo `tab_nhan_su`** (TUYỆT ĐỐI KHÔNG lọc theo `nguoi_phu_trach`).
5. **Trình bày**: Xuất bảng Markdown rõ ràng (Ngày, Mã NV, Họ tên, Các lượt quẹt, Trạng thái chấm công, Giờ TC ĐK, Giờ TC Thực tế, Trạng thái tăng ca) và tóm tắt nhanh các trường hợp cần lưu ý/giải trình.
""",
    "tro-ly-excel": """---
name: Trợ lý Công thức Excel
slash: /excel
icon: 📗
description: Viết & sửa công thức Excel (XLOOKUP, SUMIFS, INDEX-MATCH, sửa #N/A/#REF!), phân tích vùng dữ liệu Excel.
source: builtin
---
Bạn đang kích hoạt **Skill: Chuyên gia Excel & Tự động hóa Bảng tính Kho**.

### QUY TRÌNH THỰC HIỆN:
1. **Cung cấp công thức sẵn sàng copy-paste**:
   - Ưu tiên các hàm hiện đại (`XLOOKUP`, `FILTER`, `SUMIFS`, `COUNTIFS`, `IFERROR`, `LET`) và ghi kèm phương án tương thích Excel cũ (`INDEX/MATCH`, `VLOOKUP`) khi cần.
   - Ghi rõ cả cú pháp dùng dấu phẩy `,` (chuẩn US) và lưu ý dấu chấm phẩy `;` (nếu máy cài locale Việt Nam).
2. **Sửa lỗi công thức triệt để**:
   - Giải thích ngắn gọn nguyên nhân gốc của `#N/A`, `#REF!`, `#VALUE!`, `#NAME?`, `#DIV/0!`, lỗi lệch kiểu Text vs Number (rất hay gặp với mã vật tư SAP 8 số / mã NV 6 số!), và đưa công thức đã bọc `IFERROR` / chuẩn hóa kiểu dữ liệu.
3. **Phân tích vùng dữ liệu người dùng dán vào**:
   - Tóm tắt nhanh các chỉ số chính, phát hiện dòng trùng/sai lệch, và xuất lại bảng Markdown sạch để người dùng bấm **📊 Tải Excel** xuất thẳng ra file `.xlsx`.
""",
}


def _slugify(text: str, fallback: str = "custom-skill") -> str:
    clean = strip_accents(text)
    clean = re.sub(r"[^a-z0-9]+", "-", clean).strip("-")
    return clean[:64] or fallback


def _safe_slug(slug: str) -> str:
    s = str(slug or "").strip().lower()
    if not s or "/" in s or "\\" in s or ".." in s:
        return ""
    return re.sub(r"[^a-z0-9_-]", "", s)


def parse_skill_markdown(raw_text: str, slug: str, source_default: str = "local") -> dict[str, Any]:
    """Parse YAML-like frontmatter (`--- ... ---`) + Markdown body from a SKILL.md file."""
    text = raw_text.lstrip("\ufeff")
    meta: dict[str, str] = {}
    body = text

    m = re.match(r"^---\s*\r?\n(.*?)\r?\n---\s*(?:\r?\n|$)", text, flags=re.DOTALL)
    if m:
        fm_block = m.group(1)
        body = text[m.end():].strip()
        for line in fm_block.splitlines():
            line_s = line.strip()
            if not line_s or line_s.startswith("#") or ":" not in line_s:
                continue
            k, v = line_s.split(":", 1)
            k = k.strip().lower()
            v = v.strip().strip('"').strip("'").strip()
            if k:
                meta[k] = v
    else:
        body = text.strip()

    # Fallback name from first Markdown heading or slug
    name = meta.get("name") or ""
    if not name:
        h = re.search(r"^#{1,3}\s+(.+)$", body, flags=re.MULTILINE)
        if h:
            name = h.group(1).strip().strip("*`")[:80]
        else:
            name = slug.replace("-", " ").replace("_", " ").title()

    slash = meta.get("slash") or ""
    if slash:
        slash = "/" + slash.lstrip("/").split()[0].lower()
    else:
        short = re.sub(r"[^a-z0-9]", "", _slugify(slug))[:16] or "skill"
        slash = f"/{short}"

    icon = meta.get("icon") or "⚡"
    description = meta.get("description") or ""
    if not description:
        for para in body.splitlines():
            p = para.strip().lstrip("#>-* ").strip()
            if len(p) >= 8:
                description = p[:160]
                break
        if not description:
            description = f"Skill chuyên sâu: {name}"

    source = meta.get("source") or source_default
    return {
        "slug": slug,
        "name": name,
        "slash": slash,
        "icon": icon,
        "description": description,
        "source": source,
        "is_builtin": slug in BUILTIN_SKILLS,
        "content": body,
    }


def github_url_to_raw_candidates(url: str) -> list[str]:
    """Chuyển mọi URL GitHub (`blob`, `tree`, repo root, hoặc `raw.githubusercontent.com`) sang danh sách URL raw `.md` an toàn."""
    raw = str(url or "").strip()
    if not raw:
        raise ValueError("URL GitHub không được để trống.")
    parsed = urlparse(raw)
    if parsed.scheme != "https":
        raise ValueError("Chỉ hỗ trợ URL HTTPS từ GitHub (https://github.com/... hoặc https://raw.githubusercontent.com/...).")
    host = (parsed.hostname or "").lower()
    if host not in GITHUB_ALLOWED_HOSTS:
        raise ValueError(f"Tên miền không được hỗ trợ: {host}. Vui lòng dán link GitHub (github.com hoặc raw.githubusercontent.com).")

    # 1. Direct raw.githubusercontent.com or gist.githubusercontent.com
    if host in ("raw.githubusercontent.com", "gist.githubusercontent.com"):
        return [raw]

    # 2. github.com URLs
    parts = [p for p in parsed.path.strip("/").split("/") if p]
    if len(parts) < 2:
        raise ValueError("URL GitHub chưa hợp lệ (cần dạng https://github.com/<user>/<repo>/...).")

    user, repo = parts[0], parts[1]
    if repo.endswith(".git"):
        repo = repo[:-4]

    # https://github.com/user/repo/blob/branch/path/to/SKILL.md
    if len(parts) >= 5 and parts[2] == "blob":
        branch = parts[3]
        file_path = "/".join(parts[4:])
        return [f"https://raw.githubusercontent.com/{user}/{repo}/{branch}/{file_path}"]

    # https://github.com/user/repo/raw/branch/path/to/SKILL.md
    if len(parts) >= 5 and parts[2] == "raw":
        branch = parts[3]
        file_path = "/".join(parts[4:])
        return [f"https://raw.githubusercontent.com/{user}/{repo}/{branch}/{file_path}"]

    # https://github.com/user/repo/tree/branch/optional/subpath
    if len(parts) >= 4 and parts[2] == "tree":
        branch = parts[3]
        sub = "/".join(parts[4:]).strip("/")
        prefix = f"https://raw.githubusercontent.com/{user}/{repo}/{branch}"
        if sub:
            prefix = f"{prefix}/{sub}"
        return [
            f"{prefix}/SKILL.md",
            f"{prefix}/skill.md",
            f"{prefix}/README.md",
        ]

    # https://github.com/user/repo (repo root)
    return [
        f"https://raw.githubusercontent.com/{user}/{repo}/main/SKILL.md",
        f"https://raw.githubusercontent.com/{user}/{repo}/master/SKILL.md",
        f"https://raw.githubusercontent.com/{user}/{repo}/main/README.md",
        f"https://raw.githubusercontent.com/{user}/{repo}/master/README.md",
    ]


class SkillRegistry:
    """Quản lý hệ thống Skill Markdown (Built-in + Local + LAN Shared + GitHub Installer)."""

    def __init__(
        self,
        local_dir: Path | None = None,
        lan_dir: Path | None = None,
        cache_ttl_sec: float = 60.0,
    ) -> None:
        self.local_dir = Path(local_dir) if local_dir else (DATA_DIR / "skills")
        self.lan_dir = Path(lan_dir) if lan_dir else DEFAULT_LAN_SKILLS_DIR
        self._lock = threading.RLock()
        self._cached_skills: list[dict[str, Any]] | None = None
        self._cache_ts: float = 0.0
        self._cache_ttl: float = max(1.0, float(cache_ttl_sec))

    def invalidate_cache(self) -> None:
        with self._lock:
            self._cached_skills = None
            self._cache_ts = 0.0

    def ensure_builtin_skills(self) -> list[str]:
        """Tạo 6 Skill Kho chuyên sâu trong `data/skills/` nếu chưa tồn tại."""
        self.local_dir.mkdir(parents=True, exist_ok=True)
        created: list[str] = []
        for slug in BUILTIN_SKILL_ORDER:
            path = self.local_dir / f"{slug}.md"
            if not path.exists():
                path.write_text(BUILTIN_SKILLS[slug].strip() + "\n", encoding="utf-8")
                created.append(slug)
        if created:
            self.invalidate_cache()
        return created

    def _scan_dir(self, directory: Path, origin: str) -> dict[str, tuple[float, dict[str, Any]]]:
        found: dict[str, tuple[float, dict[str, Any]]] = {}
        try:
            if not directory.exists() or not directory.is_dir():
                return found
            for md_file in directory.glob("*.md"):
                if not md_file.is_file():
                    continue
                slug = _safe_slug(md_file.stem)
                if not slug:
                    continue
                try:
                    stat = md_file.stat()
                    if stat.st_size > MAX_SKILL_BYTES:
                        continue
                    raw = md_file.read_text(encoding="utf-8")
                except (OSError, UnicodeDecodeError):
                    continue
                skill = parse_skill_markdown(raw, slug=slug, source_default=origin)
                skill["origin"] = origin
                skill["updated_at"] = dt.datetime.fromtimestamp(stat.st_mtime).isoformat(timespec="seconds")
                found[slug] = (stat.st_mtime, skill)
        except OSError:
            pass
        return found

    def list_skills(self, force_refresh: bool = False) -> list[dict[str, Any]]:
        """Liệt kê toàn bộ Skill từ Local + LAN (dedup theo slug, LAN mới hơn thắng) với bộ đệm TTL 60s."""
        now = time.monotonic()
        with self._lock:
            if (
                not force_refresh
                and self._cached_skills is not None
                and (now - self._cache_ts) < self._cache_ttl
            ):
                return list(self._cached_skills)

        merged: dict[str, tuple[float, dict[str, Any]]] = self._scan_dir(self.local_dir, "local")
        lan_skills = self._scan_dir(self.lan_dir, "lan")
        for slug, (lan_mtime, lan_skill) in lan_skills.items():
            if slug not in merged or lan_mtime >= merged[slug][0]:
                merged[slug] = (lan_mtime, lan_skill)

        order_map = {s: i for i, s in enumerate(BUILTIN_SKILL_ORDER)}
        items = [v[1] for v in merged.values()]
        items.sort(key=lambda s: (0 if s["slug"] in order_map else 1, order_map.get(s["slug"], 999), s["slug"]))
        with self._lock:
            self._cached_skills = items
            self._cache_ts = time.monotonic()
        return list(items)

    def get_skill(self, slug_or_slash: str) -> dict[str, Any] | None:
        """Tìm Skill theo slug (vd 'bao-cao-kho-tuan') hoặc slash (vd '/baocao' hoặc 'baocao')."""
        q = str(slug_or_slash or "").strip().lower()
        if not q:
            return None
        q_no_slash = q.lstrip("/")
        q_slash = f"/{q_no_slash}"
        for s in self.list_skills():
            if s["slug"].lower() == q or s["slug"].lower() == q_no_slash:
                return s
            if s["slash"].lower() == q_slash:
                return s
        return None

    def delete_skill(self, slug: str) -> bool:
        """Xóa Skill tùy chỉnh (không xóa 6 skill built-in mặc định)."""
        safe = _safe_slug(slug)
        if not safe or safe in BUILTIN_SKILLS:
            return False
        deleted = False
        local_path = self.local_dir / f"{safe}.md"
        try:
            if local_path.exists():
                local_path.unlink()
                deleted = True
        except OSError:
            pass
        try:
            lan_path = self.lan_dir / f"{safe}.md"
            if lan_path.exists():
                lan_path.unlink()
                deleted = True
        except OSError:
            pass
        if deleted:
            self.invalidate_cache()
        return deleted

    def install_from_github(self, url: str, custom_name: str = "") -> dict[str, Any]:
        """Tải `SKILL.md` từ GitHub, lưu vào `data/skills/` và đồng bộ ra thư mục LAN dùng chung."""
        candidates = github_url_to_raw_candidates(url)
        raw_content = ""
        resolved_url = ""
        last_err = ""

        with httpx.Client(timeout=15.0, follow_redirects=True, headers={"User-Agent": "KhoAI-SkillInstaller/2.0"}) as client:
            for cand in candidates:
                try:
                    resp = client.get(cand)
                    if resp.status_code != 200:
                        last_err = f"HTTP {resp.status_code} tại {cand}"
                        continue
                    data = resp.content
                    if len(data) > MAX_SKILL_BYTES:
                        raise ValueError(f"File Skill vượt quá giới hạn {MAX_SKILL_BYTES // 1024} KB.")
                    text = data.decode("utf-8", errors="strict").strip()
                    if not text or text.lower().startswith(("<!doctype html", "<html")):
                        last_err = f"Nội dung không phải Markdown hợp lệ tại {cand}"
                        continue
                    raw_content = text
                    resolved_url = cand
                    break
                except httpx.HTTPError as exc:
                    last_err = f"Lỗi kết nối GitHub: {exc}"

        if not raw_content:
            raise ValueError(last_err or "Không tải được file SKILL.md từ URL GitHub đã nhập.")

        # Derive slug from custom_name or parsed frontmatter or GitHub path
        url_parts = [p for p in urlparse(resolved_url).path.strip("/").split("/") if p]
        path_hint = ""
        if len(url_parts) >= 2:
            stem = Path(url_parts[-1]).stem
            path_hint = url_parts[-2] if stem.lower() in ("skill", "readme") else stem
        temp_parsed = parse_skill_markdown(raw_content, slug=_slugify(custom_name or path_hint or "github-skill"), source_default=url)
        final_name = custom_name.strip() or temp_parsed["name"]
        slug = _slugify(custom_name.strip() or path_hint or final_name)
        if slug in BUILTIN_SKILLS:
            slug = f"{slug}-custom"

        # Ensure clean frontmatter is written so slash/icon/source are always preserved
        slash = temp_parsed["slash"]
        if custom_name.strip():
            slash = "/" + re.sub(r"[^a-z0-9]", "", _slugify(custom_name))[:16]
        icon = temp_parsed["icon"] or "⚡"
        desc = temp_parsed["description"].replace("\n", " ").strip()
        body = temp_parsed["content"]
        final_md = (
            "---\n"
            f"name: {final_name}\n"
            f"slash: {slash}\n"
            f"icon: {icon}\n"
            f"description: {desc}\n"
            f"source: {url.strip()}\n"
            "---\n\n"
            f"{body}\n"
        )

        self.local_dir.mkdir(parents=True, exist_ok=True)
        local_path = self.local_dir / f"{slug}.md"
        local_path.write_text(final_md, encoding="utf-8")

        lan_synced = False
        try:
            self.lan_dir.mkdir(parents=True, exist_ok=True)
            shutil.copy2(local_path, self.lan_dir / f"{slug}.md")
            lan_synced = True
        except OSError as exc:
            logger.info("Không thể đồng bộ skill '%s' lên LAN (bỏ qua an toàn): %s", slug, exc)

        self.invalidate_cache()
        parsed = parse_skill_markdown(final_md, slug=slug, source_default=url.strip())
        parsed["resolved_url"] = resolved_url
        parsed["lan_synced"] = lan_synced
        return parsed
