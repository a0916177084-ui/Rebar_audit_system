# -*- coding: utf-8 -*-
"""
通用 AutoCAD 無頭 DWG 轉 DXF 批次引擎
支援單一檔案或整個資料夾（含 glob 篩選），自動偵測本機 AutoCAD accoreconsole.exe，
全程使用純 ASCII 暫存路徑避免中文路徑編碼問題，且絕不修改原始 DWG 檔案。
"""

import argparse
import concurrent.futures
import shutil
import subprocess
import sys
import time
import uuid
from pathlib import Path

import ezdxf

ASCII_TMP_ROOT = Path(r"C:\Users\Public\dwg2dxf_skill_tmp")


def find_accoreconsole(custom_path: str | None = None) -> Path | None:
    """自動尋找本機 AutoCAD accoreconsole.exe（優先最新版本）"""
    if custom_path:
        p = Path(custom_path)
        return p if p.exists() else None
    autodesk_dir = Path(r"C:\Program Files\Autodesk")
    if autodesk_dir.exists():
        cands = sorted(autodesk_dir.glob("AutoCAD */accoreconsole.exe"), reverse=True)
        if cands:
            return cands[0]
    found = shutil.which("accoreconsole.exe")
    return Path(found) if found else None


def convert_one(
    accore: Path,
    src_dwg: Path,
    dst_dxf: Path,
    work_dir: Path,
    skip_existing: bool = True,
    verify_ezdxf: bool = True,
) -> tuple[str, bool, str]:
    """轉換單一 DWG 為 DXF 2018 ASCII"""
    if not src_dwg.exists():
        return src_dwg.name, False, f"來源檔案不存在: {src_dwg}"
    if skip_existing and dst_dxf.exists() and dst_dxf.stat().st_size > 1000:
        return src_dwg.name, True, f"SKIP (已存在 {dst_dxf.stat().st_size:,}B)"

    work_dir.mkdir(parents=True, exist_ok=True)
    tin = work_dir / "in.dwg"
    tout = work_dir / "out.dxf"
    tscr = work_dir / "run.scr"

    try:
        shutil.copy2(src_dwg, tin)
        out_fwd = str(tout).replace("\\", "/")
        tscr.write_text(
            f'FILEDIA 0\nCMDDIA 0\n_.DXFOUT "{out_fwd}" _V 2018 16\n_.QUIT _Y\n',
            encoding="ascii",
        )
        cmd = [str(accore), "/i", str(tin), "/s", str(tscr), "/l", "en-US"]
        subprocess.run(cmd, capture_output=True, timeout=120)

        if not tout.exists() or tout.stat().st_size == 0:
            tscr.write_text(
                f'FILEDIA 0\nCMDDIA 0\n_.SAVEAS DXF _V 2018 16 "{out_fwd}"\n_.QUIT _Y\n',
                encoding="ascii",
            )
            subprocess.run(cmd, capture_output=True, timeout=120)

        if not tout.exists() or tout.stat().st_size == 0:
            return src_dwg.name, False, "轉檔失敗（未產生有效 DXF）"

        dst_dxf.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(tout, dst_dxf)

        if verify_ezdxf:
            doc = ezdxf.readfile(str(dst_dxf))
            cnt = len(doc.modelspace())
            return src_dwg.name, True, f"OK ({dst_dxf.stat().st_size:,}B, msp={cnt})"
        return src_dwg.name, True, f"OK ({dst_dxf.stat().st_size:,}B)"
    except Exception as e:
        return src_dwg.name, False, f"例外錯誤: {e}"
    finally:
        shutil.rmtree(work_dir, ignore_errors=True)


def batch_convert(
    inputs: list[Path],
    output_dir: Path,
    pattern: str = "*.dwg",
    workers: int = 4,
    skip_existing: bool = True,
    accore_path: str | None = None,
) -> tuple[list[Path], list[tuple[str, str]]]:
    """批次轉換多個檔案或目錄下的 DWG，回傳 (成功之 DXF 路徑清單, 失敗清單)"""
    accore = find_accoreconsole(accore_path)
    if accore is None:
        raise FileNotFoundError(
            "找不到 AutoCAD accoreconsole.exe，請確認已安裝 AutoCAD 或透過 --accore 指定路徑。"
        )

    src_files: list[Path] = []
    for inp in inputs:
        if inp.is_file() and inp.suffix.lower() == ".dwg":
            src_files.append(inp)
        elif inp.is_dir():
            src_files.extend(sorted(inp.glob(pattern)))

    if not src_files:
        return [], []

    output_dir.mkdir(parents=True, exist_ok=True)
    run_tmp = ASCII_TMP_ROOT / uuid.uuid4().hex[:8]
    run_tmp.mkdir(parents=True, exist_ok=True)

    ok_dxfs: list[Path] = []
    fails: list[tuple[str, str]] = []

    def _job(idx_src: tuple[int, Path]):
        idx, src = idx_src
        dst = output_dir / (src.stem + ".dxf")
        name, ok, msg = convert_one(accore, src, dst, run_tmp / f"w_{idx}", skip_existing=skip_existing)
        return dst, name, ok, msg

    t0 = time.time()
    print(f"[dwg_to_dxf] 使用 {accore.parent.name} 轉換 {len(src_files)} 檔 -> {output_dir}")
    try:
        with concurrent.futures.ThreadPoolExecutor(max_workers=max(1, workers)) as ex:
            for dst, name, ok, msg in ex.map(_job, enumerate(src_files, 1)):
                print(f"  {'PASS' if ok else 'FAIL'} {name} -> {msg}")
                if ok:
                    ok_dxfs.append(dst)
                else:
                    fails.append((name, msg))
    finally:
        shutil.rmtree(run_tmp, ignore_errors=True)

    print(f"[dwg_to_dxf] 完成：成功 {len(ok_dxfs)}/{len(src_files)}，耗時 {time.time() - t0:.1f}s")
    return ok_dxfs, fails


def main() -> int:
    parser = argparse.ArgumentParser(description="批次將 AutoCAD DWG 轉換為 DXF 2018")
    parser.add_argument("--input", "-i", action="append", required=True, help="來源 DWG 檔案或資料夾（可多次指定）")
    parser.add_argument("--output", "-o", required=True, help="輸出 DXF 資料夾路徑")
    parser.add_argument("--pattern", default="*.dwg", help="當來源為資料夾時的檔名篩選樣式（預設 *.dwg）")
    parser.add_argument("--workers", type=int, default=4, help="平行轉檔執行緒數（預設 4）")
    parser.add_argument("--force", action="store_true", help="強制覆蓋已存在的 DXF")
    parser.add_argument("--accore", default=None, help="手動指定 accoreconsole.exe 路徑")
    args = parser.parse_args()

    try:
        _, fails = batch_convert(
            inputs=[Path(p) for p in args.input],
            output_dir=Path(args.output),
            pattern=args.pattern,
            workers=args.workers,
            skip_existing=not args.force,
            accore_path=args.accore,
        )
        return 2 if fails else 0
    except Exception as e:
        print(f"[ERROR] {e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
