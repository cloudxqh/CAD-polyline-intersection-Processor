"""通过 Surfer 15 批量将 XYZ 文本转换为 GRD。"""

import math
import re
import subprocess
import time
from pathlib import Path
from tempfile import TemporaryDirectory

import pythoncom
import win32com.client


# 修改默认值后，控制台直接回车即可采用这些设置。
DEFAULT_INPUT_DIR = Path(__file__).resolve().parent
DEFAULT_OUTPUT_DIR = None  # 跟随输入目录
DEFAULT_PREFIX = "F_"
DEFAULT_EXTENSION = ".TXT"
DEFAULT_COLUMNS = (2, 3, 5)
DEFAULT_SKIP_ROWS = 0
DEFAULT_ALGORITHM = 9
DEFAULT_X_MIN = DEFAULT_X_MAX = None  # 按当前文件自动取极值
DEFAULT_Y_MIN = DEFAULT_Y_MAX = None
DEFAULT_X_SPACING = DEFAULT_Y_SPACING = 10.0
DEFAULT_OVERWRITE = True
SURFER_PROG_ID = "Surfer.Application.2"
SURFER_VISIBLE = False
SURFER_PATH = r"D:\Golden Software\Surfer 15\Surfer.exe"
SURFER_FALLBACK_PATH = r"C:\Program Files (x86)\Golden Software\Surfer 15\Surfer.exe"
SURFER_VAR_LINEAR = 3  # Surfer 15 类型库中的 srfVarLinear
GRID_OUT_FMT = 3  # Surfer 7 二进制网格

ALGORITHMS = {
    1: "反距离加权", 2: "克里金", 3: "最小曲率", 4: "改进谢别德",
    5: "自然邻域", 6: "最近邻", 7: "多项式回归", 8: "径向基",
    9: "线性三角插值",
}


def start_surfer(executable=SURFER_PATH):
    """连接 Surfer，必要时按原脚本方式启动后重试。"""
    try:
        app = win32com.client.Dispatch(SURFER_PROG_ID)
    except pythoncom.com_error:
        path = Path(executable)
        if not path.is_file():
            path = Path(SURFER_FALLBACK_PATH)
        if not path.is_file():
            raise FileNotFoundError(f"找不到 Surfer.exe：{executable} 或 {path}")
        subprocess.Popen([str(path), "/i"], stdout=subprocess.DEVNULL,
                         stderr=subprocess.DEVNULL, creationflags=subprocess.CREATE_NO_WINDOW)
        time.sleep(3)
        for attempt in range(5):
            try:
                app = win32com.client.GetActiveObject(SURFER_PROG_ID)
                break
            except pythoncom.com_error as error:
                if attempt == 4:
                    raise RuntimeError(f"无法连接到 Surfer：{error}") from error
                time.sleep(1)
    app.Visible = SURFER_VISIBLE
    return app


def grid_geometry(lower, upper, spacing):
    width = upper - lower
    if not math.isfinite(width) or width <= 0:
        raise ValueError("网格最大值必须大于最小值，且范围必须有限")
    # 两端都放置节点，间隔数取最接近目标间距的整数。
    ratio = width / spacing
    if not math.isfinite(ratio) or ratio >= 2147483646.5:
        raise ValueError("网格节点数超出 Surfer 允许的整数范围")
    intervals = max(1, math.floor(ratio + 0.5))
    return intervals + 1, width / intervals


def write_grid(app, source, target, columns, algorithm, bounds, dimensions):
    """调用 Surfer 15，并在成功后替换目标网格。"""
    target = Path(target).resolve()
    with TemporaryDirectory(dir=target.parent) as folder:
        staged = Path(folder) / "grid.grd"
        # 可选参数默认由 Surfer 处理。
        args = [pythoncom.Missing] * 51
        args[:4] = [str(Path(source).resolve()), *columns]
        args[8:16] = [*dimensions, *bounds, algorithm, False]
        args[49:51] = [str(staged), GRID_OUT_FMT]
        if algorithm == 2:
            # Surfer 15 可能返回 True 却不落盘。显式传入原生线性变差组件，
            # 与界面默认模型一致。Param1 是线性斜率。
            args[33] = app.NewVarioComponent(SURFER_VAR_LINEAR, 1.0)
        diagnostics = []
        for omitted in (pythoncom.Missing, None):
            # Surfer 15 的旧 COM 接口也接受空 Variant。重试只改变缺省参数的传递方式。
            call_args = [omitted if arg is pythoncom.Missing else arg for arg in args]
            try:
                result = app.GridData(*call_args)
            except pythoncom.com_error as error:
                diagnostics.append(f"{omitted!r}: {error}")
            else:
                if staged.is_file():
                    with staged.open("rb") as grid:
                        signature = grid.read(4)
                    if signature == b"DSRB" and staged.stat().st_size > 4:
                        # 以本次实际写出的 Surfer 7 网格为准。
                        staged.replace(target)
                        return
                    diagnostics.append(f"{omitted!r}: 返回 {result!r}，网格头 {signature!r}")
                else:
                    diagnostics.append(f"{omitted!r}: 返回 {result!r}，未写出网格")
            staged.unlink(missing_ok=True)

        details = "；".join(diagnostics)
        raise RuntimeError(
            f"Surfer 未写出有效网格，列={columns}，范围={bounds}，"
            f"节点={dimensions}；{details}"
        )


def ask(label, default, parse=str, display=None):
    shown = display if display is not None else default
    while True:
        raw = input(f"{label} [{shown}]：").strip()
        try:
            return parse(raw) if raw else default
        except ValueError as error:
            print(f"输入无效：{error}")


def input_directory(raw):
    path = Path(raw.strip('"')).expanduser().resolve()
    if not path.is_dir():
        raise ValueError("输入目录不存在")
    return path


def output_directory(raw):
    path = Path(raw.strip('"')).expanduser().resolve()
    if path.exists() and not path.is_dir():
        raise ValueError("输出路径必须是目录")
    return path


def file_extension(raw):
    extension = raw.lstrip(".")
    if not extension or not extension.isalnum():
        raise ValueError("请输入扩展名，例如 .TXT")
    return "." + extension


def columns_from_text(raw):
    values = tuple(int(part) for part in re.split(r"[,，\s]+", raw))
    if len(values) != 3 or min(values) < 1 or len(set(values)) != 3:
        raise ValueError("请输入三个不同的正整数，例如 2,3,5")
    return values


def skip_rows_from_text(raw):
    value = int(raw)
    if value < 0:
        raise ValueError("跳过行数必须大于或等于 0")
    return value


def algorithm_from_text(raw):
    if raw.isdecimal() and int(raw) in ALGORITHMS:
        return int(raw)
    raise ValueError("请输入菜单中的算法编号")


def finite_number(raw):
    value = float(raw)
    if not math.isfinite(value):
        raise ValueError("请输入有限数值")
    return value


def positive_spacing(raw):
    value = finite_number(raw)
    if value <= 0:
        raise ValueError("间距必须大于 0")
    return value


def optional_bound(raw):
    return None if raw.casefold() in {"自动", "auto"} else finite_number(raw)


def yes_no(raw):
    answer = raw.casefold()
    if answer in {"y", "是"}:
        return True
    if answer in {"n", "否"}:
        return False
    raise ValueError("请输入 Y 或 N")


def prepare_xyz(source, destination, columns, skip_rows):
    """导出有效 XYZ，确保范围统计和插值基于相同数据点。"""
    points = []
    with source.open(encoding="utf-8-sig", errors="replace") as data:
        for line_number, line in enumerate(data, 1):
            if line_number <= skip_rows:
                continue
            # CSV 中的空字段保留列位置，避免把后面的值移到前一列。
            fields = line.split(",") if "," in line else line.split()
            try:
                point = tuple(finite_number(fields[col - 1]) for col in columns)
            except (ValueError, IndexError):
                continue
            points.append(point)
    if len(points) < 3:
        raise ValueError("有效 XYZ 数据点少于 3 个，请检查列号和跳过行数")
    with destination.open("w", encoding="ascii") as data:
        for point in points:
            data.write(" ".join(map(str, point)) + "\n")
    x, y, _ = zip(*points)
    return min(x), max(x), min(y), max(y)


def main():
    source_dir = ask("输入目录", DEFAULT_INPUT_DIR, input_directory)
    target_dir = ask("输出目录", DEFAULT_OUTPUT_DIR or source_dir, output_directory)
    prefix = ask("文件前缀", DEFAULT_PREFIX)
    extension = ask("扩展名", DEFAULT_EXTENSION, file_extension)
    columns = ask("XYZ 列号", DEFAULT_COLUMNS, columns_from_text)
    skip_rows = ask("跳过的开头行数", DEFAULT_SKIP_ROWS, skip_rows_from_text)
    print("算法：" + "，".join(f"{key}={name}" for key, name in ALGORITHMS.items()))
    algorithm = ask("算法编号", DEFAULT_ALGORITHM, algorithm_from_text)
    bounds = []
    spacings = []
    for axis, lower, upper, spacing in (
        ("X", DEFAULT_X_MIN, DEFAULT_X_MAX, DEFAULT_X_SPACING),
        ("Y", DEFAULT_Y_MIN, DEFAULT_Y_MAX, DEFAULT_Y_SPACING),
    ):
        low = ask(f"{axis} 最小值", lower, optional_bound, "自动" if lower is None else lower)
        while True:
            high = ask(f"{axis} 最大值", upper, optional_bound, "自动" if upper is None else upper)
            if low is None or high is None or high > low:
                break
            print("最大值必须大于最小值")
        bounds.extend((low, high))
        spacings.append(ask(f"{axis} 目标间距", spacing, positive_spacing))
    overwrite = ask("覆盖已有网格 (Y/N)", DEFAULT_OVERWRITE, yes_no, "Y" if DEFAULT_OVERWRITE else "N")

    sources = sorted(
        path for path in source_dir.iterdir()
        if path.is_file() and path.name.casefold().startswith(prefix.casefold())
        and path.suffix.casefold() == extension.casefold()
    )
    if not sources:
        print("没有找到匹配的输入文件。")
        return 1

    target_dir.mkdir(parents=True, exist_ok=True)
    app = None
    success = skipped = failed = 0
    for source in sources:
        target = target_dir / source.with_suffix(".grd").name
        if source.resolve() == target.resolve():
            print(f"失败：{source.name}，输入与输出为同一文件")
            failed += 1
            continue
        if target.exists() and not overwrite:
            print(f"跳过：{target.name} 已存在")
            skipped += 1
            continue
        try:
            with TemporaryDirectory() as folder:
                xyz = Path(folder) / "points.dat"
                extents = prepare_xyz(source, xyz, columns, skip_rows)
                limits = tuple(auto if value is None else value for value, auto in zip(bounds, extents))
                nx, dx = grid_geometry(*limits[:2], spacings[0])
                ny, dy = grid_geometry(*limits[2:], spacings[1])
                if app is None:
                    try:
                        app = start_surfer()
                    except (OSError, RuntimeError, pythoncom.com_error) as error:
                        print(f"Surfer 启动或连接失败，批处理已停止：{error}")
                        return 1
                write_grid(app, xyz, target, (1, 2, 3), algorithm, limits, (nx, ny))
            print(f"完成：{target.name}，节点 {nx} × {ny}，实际间距 X={dx:.8g}、Y={dy:.8g}")
            success += 1
        except (OSError, ValueError, OverflowError, RuntimeError, pythoncom.com_error) as error:
            print(f"失败：{source.name}，算法 {ALGORITHMS[algorithm]}，{error}")
            failed += 1
    print(f"成功 {success}，跳过 {skipped}，失败 {failed}")
    return int(failed > 0)


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except OSError as error:
        print(f"文件或目录操作失败：{error}")
        raise SystemExit(1)
    except (EOFError, KeyboardInterrupt):
        print("\n已取消。")
        raise SystemExit(1)
