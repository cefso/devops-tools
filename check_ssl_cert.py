#!/usr/bin/env python3
"""
SSL 证书过期时间检测脚本
支持从 xlsx 文件读取域名，或手动输入域名，检测各域名的 SSL 证书过期时间
"""

import ssl
import socket
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path

try:
    import openpyxl
except ImportError:
    print("请先安装 openpyxl: pip install openpyxl")
    exit(1)


def get_ssl_expiry(hostname: str, port: int = 443, timeout: int = 10) -> tuple[datetime | None, str | None]:
    """
    获取指定域名的 SSL 证书过期时间
    返回 (过期时间, 错误信息)，成功时错误为 None
    """
    context = ssl.create_default_context()
    try:
        with socket.create_connection((hostname, port), timeout=timeout) as sock:
            with context.wrap_socket(sock, server_hostname=hostname) as ssock:
                cert = ssock.getpeercert()
                # 解析 notAfter 时间
                expiry_str = cert.get("notAfter")
                if expiry_str:
                    # 格式: 'Jan 30 12:00:00 2026 GMT'
                    expiry = datetime.strptime(expiry_str, "%b %d %H:%M:%S %Y %Z")
                    return expiry, None
                return None, "证书中未找到过期时间"
    except ssl.SSLCertVerificationError as e:
        return None, f"证书验证失败: {e}"
    except socket.gaierror as e:
        return None, f"域名解析失败: {e}"
    except socket.timeout:
        return None, "连接超时"
    except Exception as e:
        return None, str(e)


def read_xlsx_columns(filepath: Path) -> list[list]:
    """读取 xlsx 第一行作为表头，返回所有行数据（表头 + 数据行）"""
    wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    return rows


def column_letter_to_index(col: str) -> int:
    """将 Excel 列字母转为 0-based 索引，如 A->0, B->1, AA->26"""
    col = col.strip().upper()
    idx = 0
    for c in col:
        idx = idx * 26 + (ord(c) - ord("A") + 1)
    return idx - 1


def prompt_column(header_row: list, prompt: str, optional: bool = False) -> int | None:
    """
    交互式让用户选择列
    optional=True 时用户可输入空跳过
    返回 0-based 列索引，跳过时返回 None
    """
    print(f"\n{prompt}")
    print("可用列（表头）：")
    for i, h in enumerate(header_row):
        display = str(h) if h is not None else f"(空)"
        print(f"  [{i}] {display}")
    hint = "（直接回车可跳过）" if optional else ""
    while True:
        try:
            raw = input(f"请输入列序号 (0-based 数字){hint}: ").strip()
            if optional and raw == "":
                return None
            idx = int(raw)
            if 0 <= idx < len(header_row):
                return idx
            print("列序号超出范围，请重新输入")
        except ValueError:
            print("请输入有效数字")


def is_txt_record(record_type: str) -> bool:
    """判断是否为 TXT 记录类型（检测时排除，不参与 SSL 检测）"""
    if not record_type:
        return False
    return "TXT" in record_type.upper()


def read_xlsx_and_pick_host_column() -> tuple[list[str], Path, list, dict[str, list]] | None:
    """
    读取 xlsx，让用户选择「主机记录」列，可选「记录类型」列。
    若选了记录类型列则仅保留非 TXT 的主机记录；未选则使用所有主机记录。
    返回 (host_records_list, path, header_row, host_record_to_row)，失败返回 None。
    """
    while True:
        xlsx_path = input("\n请输入 xlsx 文件路径（含主机记录 www、app、test 等的那一列）: ").strip()
        if not xlsx_path:
            print("路径不能为空")
            continue
        path = Path(xlsx_path).expanduser().resolve()
        if not path.exists():
            print(f"文件不存在: {path}")
            continue
        if path.suffix.lower() not in (".xlsx", ".xls"):
            print("请提供 .xlsx 文件")
            continue
        break

    try:
        rows = read_xlsx_columns(path)
    except Exception as e:
        print(f"读取文件失败: {e}")
        return None
    if not rows:
        print("文件为空或无法读取")
        return None

    header_row = list(rows[0])
    data_rows = rows[1:]
    print(f"\n已读取表头，共 {len(data_rows)} 行数据")

    host_record_col = prompt_column(
        header_row,
        "【必选】主机记录在哪一列？（如 www、app、test 等）",
        optional=False,
    )
    if host_record_col is None:
        return None

    record_type_col = prompt_column(
        header_row,
        "【可选】记录类型在哪一列？（如 A、CNAME、TXT 等；不选则检测所有主机记录，选了则排除 TXT 记录）",
        optional=True,
    )

    # 从该列取唯一非空值；若选了记录类型列则排除 TXT 行；同时保留每个主机记录对应的首行（所有列）
    host_records = set()
    host_record_to_row: dict[str, list] = {}
    num_cols = len(header_row)
    for row in data_rows:
        if len(row) <= host_record_col:
            continue
        if record_type_col is not None:
            rec_type = ""
            if len(row) > record_type_col and row[record_type_col] is not None:
                rec_type = str(row[record_type_col]).strip()
            if is_txt_record(rec_type):
                continue
        val = row[host_record_col]
        if val is None:
            continue
        s = str(val).strip()
        if s and not s.startswith("#"):
            host_records.add(s)
            if s not in host_record_to_row:
                full_row = list(row) if isinstance(row, (list, tuple)) else [row]
                full_row = full_row + [None] * max(0, num_cols - len(full_row))
                full_row = full_row[:num_cols]
                host_record_to_row[s] = full_row

    return (sorted(host_records), path, header_row, host_record_to_row)


def get_domains_from_manual() -> tuple[dict[str, tuple[str, str]], Path, list, dict[str, list]] | None:
    """
    手动输入主域名，主机记录从 xlsx 指定列读取（排除 TXT 记录类型），拼接为 主机记录.主域名 后检测。
    例如输入 domain.com，xlsx 列为 www、app、test → 检测 www.domain.com、app.domain.com、test.domain.com
    返回 (domain_meta, path, header_row, domain_to_row)，失败返回 None。
    """
    print("\n请输入主域名（不含主机前缀），多个用逗号或空格分隔。例如: domain.com")
    raw = input("主域名: ").strip()
    if not raw:
        print("未输入主域名")
        return None
    base_domains = [d.strip() for d in raw.replace(",", " ").split() if d.strip()]
    if not base_domains:
        return None

    # 从 xlsx 读取主机记录列
    result = read_xlsx_and_pick_host_column()
    if result is None:
        return None
    host_records_list, path, header_row, host_record_to_row = result
    if not host_records_list:
        print("xlsx 中未读取到任何主机记录")
        return None

    num_cols = len(header_row)
    empty_row = [None] * num_cols  # 无对应原行时使用

    print(f"\n将从 xlsx 读取到的主机记录: {', '.join(host_records_list)}")
    print("将检测以下完整域名:")

    domain_meta: dict[str, tuple[str, str]] = {}
    domain_to_row: dict[str, list] = {}
    for base in base_domains:
        base = base.strip().rstrip(".")
        for host_rec in host_records_list:
            host_rec = host_rec.strip()
            if not host_rec or host_rec in ("@", ""):
                full_domain = base
                row_key = "@"
            else:
                full_domain = f"{host_rec}.{base}"
                row_key = host_rec
            if full_domain not in domain_meta:
                domain_meta[full_domain] = (host_rec or "@", "")
                domain_to_row[full_domain] = list(host_record_to_row.get(row_key, empty_row))
                print(f"  - {full_domain}")

    return (domain_meta, path, header_row, domain_to_row)


def get_domains_from_xlsx() -> tuple[dict[str, tuple[str, str]], Path, list, dict[str, list]] | None:
    """从 xlsx 读取并选择列，返回 (domain_meta, path, header_row, domain_to_row)，失败返回 None"""
    while True:
        xlsx_path = input("\n请输入 xlsx 文件路径: ").strip()
        if not xlsx_path:
            print("路径不能为空")
            continue
        path = Path(xlsx_path).expanduser().resolve()
        if not path.exists():
            print(f"文件不存在: {path}")
            continue
        if path.suffix.lower() not in (".xlsx", ".xls"):
            print("请提供 .xlsx 文件")
            continue
        break

    try:
        rows = read_xlsx_columns(path)
    except Exception as e:
        print(f"读取文件失败: {e}")
        return None
    if not rows:
        print("文件为空或无法读取")
        return None

    header_row = list(rows[0])
    data_rows = rows[1:]
    print(f"\n已读取表头，共 {len(data_rows)} 行数据")

    domain_col = prompt_column(
        header_row,
        "【必选】域名在哪一列？（用于检测 SSL 的域名，如 www.example.com）",
        optional=False,
    )
    if domain_col is None:
        print("必须指定域名列")
        return None

    record_type_col = prompt_column(
        header_row,
        "【可选】记录类型在哪一列？（如 A、CNAME、TXT 等；不选则检测所有，选了则排除 TXT 记录）",
        optional=True,
    )

    host_record_col = prompt_column(
        header_row,
        "【必选】主机记录在哪一列？",
        optional=False,
    )
    if host_record_col is None:
        print("必须指定主机记录列")
        return None

    domain_meta: dict[str, tuple[str, str]] = {}
    domain_to_row: dict[str, list] = {}  # 每个域名对应原表的一整行（保留所有列）
    num_cols = len(header_row)
    for row in data_rows:
        if len(row) <= domain_col or row[domain_col] is None:
            continue
        rec_type = ""
        if record_type_col is not None and len(row) > record_type_col and row[record_type_col] is not None:
            rec_type = str(row[record_type_col]).strip()
        if record_type_col is not None and is_txt_record(rec_type):
            continue
        domain = str(row[domain_col]).strip()
        if not domain or domain.startswith("#"):
            continue
        host_rec = ""
        if host_record_col is not None and len(row) > host_record_col and row[host_record_col] is not None:
            host_rec = str(row[host_record_col]).strip()
        if domain not in domain_meta:
            # 保留该行所有列，不足的用空值补齐到表头长度
            full_row = list(row) if isinstance(row, (list, tuple)) else [row]
            full_row = full_row + [None] * max(0, num_cols - len(full_row))
            full_row = full_row[:num_cols]
            domain_meta[domain] = (host_rec, rec_type)
            domain_to_row[domain] = full_row
    return (domain_meta, path, header_row, domain_to_row)


def _status_str(expiry: datetime | None, err: str | None, now: datetime) -> tuple[str, int | None, str]:
    """返回 (过期时间字符串, 剩余天数, 检测状态)；时间为 UTC，值中不包含 UTC 字样，便于排序"""
    if err:
        return ("", None, f"失败: {err}")
    if expiry is None:
        return ("", None, "失败: 无过期时间")
    days_left = (expiry - now).days
    expiry_str = expiry.strftime("%Y-%m-%d %H:%M:%S")
    if days_left < 0:
        return (expiry_str, days_left, "已过期")
    if days_left <= 30:
        return (expiry_str, days_left, "即将过期")
    return (expiry_str, days_left, "正常")


def write_result_xlsx(
    path: Path,
    header_row: list,
    domain_to_row: dict[str, list],
    results: list[tuple],
) -> None:
    """将检测结果写入与原 xlsx 同目录的新文件，保留原表所有列并追加检测结果列"""
    now = datetime.utcnow()
    result_cols = ["证书过期时间(UTC)", "剩余天数", "检测状态"]
    out_header = list(header_row) + result_cols
    num_cols = len(header_row)

    out_path = path.parent / f"{path.stem}_ssl检测结果.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "SSL检测结果"
    ws.append(out_header)

    for domain, host_rec, rec_type, expiry, err in results:
        expiry_str, days_left, status = _status_str(expiry, err, now)
        row = domain_to_row.get(domain)
        if row is None:
            row = [None] * num_cols
        else:
            row = list(row)[:num_cols]
        row = row + [None] * max(0, num_cols - len(row))
        row = row[:num_cols]
        ws.append(row + [expiry_str, days_left if days_left is not None else "", status])

    wb.save(out_path)
    print(f"\n检测结果已写入: {out_path}")


def run_detection(
    domain_meta: dict[str, tuple[str, str]],
    output_info: tuple[Path, list, dict[str, list]] | None = None,
) -> None:
    """根据 domain_meta 执行 SSL 检测并打印结果（并发检测以提升速度）；可选将结果写入 xlsx"""
    domains_sorted = sorted(domain_meta.keys())
    total = len(domains_sorted)
    max_workers = min(20, max(1, total))  # 并发数，最多 20
    print(f"\n将检测 {total} 个域名的 SSL 证书过期时间（并发数 {max_workers}）...")
    print("-" * 60)

    results = []
    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        future_to_domain = {executor.submit(get_ssl_expiry, domain): domain for domain in domains_sorted}
        for future in as_completed(future_to_domain):
            domain = future_to_domain[future]
            try:
                expiry, err = future.result()
            except Exception as e:
                expiry, err = None, str(e)
            host_rec, rec_type = domain_meta[domain]
            results.append((domain, host_rec, rec_type, expiry, err)) 
            print(f"  检测中 已完成 [{len(results)}/{total}] {domain}", flush=True)

    results.sort(key=lambda x: x[0])  # 按域名排序便于查看
    now = datetime.utcnow()
    print()
    for domain, host_rec, rec_type, expiry, err in results:
        extra = []
        if host_rec:
            extra.append(f"主机记录={host_rec}")
        if rec_type:
            extra.append(f"记录类型={rec_type}")
        suffix = " | " + ", ".join(extra) if extra else ""
        if err:
            print(f"  {domain}{suffix}: 失败 - {err}")
        else:
            days_left = (expiry - now).days
            expiry_str = expiry.strftime("%Y-%m-%d %H:%M:%S UTC")
            if days_left < 0:
                print(f"  {domain}{suffix}: 已过期 ({expiry_str})")
            elif days_left <= 30:
                print(f"  {domain}{suffix}: 即将过期 剩余 {days_left} 天 - {expiry_str}")
            else:
                print(f"  {domain}{suffix}: 剩余 {days_left} 天 - {expiry_str}")

    print("-" * 60)
    print("检测完成")

    if output_info:
        path, header_row, domain_to_row = output_info
        try:
            write_result_xlsx(path, header_row, domain_to_row, results)
        except Exception as e:
            print(f"写入结果文件失败: {e}")


def main():
    print("=" * 50)
    print("SSL 证书过期时间检测")
    print("=" * 50)

    # 1. 选择输入方式：xlsx 或 手动输入
    print("\n请选择域名输入方式：")
    print("  [1] 从 xlsx 文件读取（需选择域名列、主机记录列等）")
    print("  [2] 手动输入主域名，主机记录从 xlsx 列读取并拼接（如输入 domain.com + 列 www/app/test；可选记录类型列则排除 TXT）")
    output_info: tuple[Path, list, dict[str, list]] | None = None
    while True:
        choice = input("请输入 1 或 2: ").strip()
        if choice == "1":
            result = get_domains_from_xlsx()
            if result is None:
                return
            domain_meta, path, header_row, domain_to_row = result
            if not domain_meta:
                print("未找到有效域名，请检查 xlsx 及列选择")
                return
            output_info = (path, header_row, domain_to_row)
            break
        if choice == "2":
            result = get_domains_from_manual()
            if not result:
                return
            domain_meta, path, header_row, domain_to_row = result
            if not domain_meta:
                print("未找到有效域名")
                return
            output_info = (path, header_row, domain_to_row)
            break
        print("请输入 1 或 2")

    run_detection(domain_meta, output_info)


if __name__ == "__main__":
    main()
