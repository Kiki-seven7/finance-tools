#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""工作台冒烟评测：起本地服务 -> 走真实上传链路 -> 断言结果 -> 关闭。

用法: python workbench/tests/smoke_test.py
输出: 控制台逐项 PASS/FAIL + workbench/tests/smoke_report.json
"""
import base64
import json
import os
import subprocess
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
PORT = 8799
BASE = f"http://127.0.0.1:{PORT}"
SAMPLES = Path(__file__).resolve().parent / "samples"
REPORT = Path(__file__).resolve().parent / "smoke_report.json"


def post_run(skill_id, path, period=""):
    raw = Path(path).read_bytes()
    body = json.dumps({
        "skill_id": skill_id, "filename": Path(path).name,
        "content_b64": base64.b64encode(raw).decode(), "period": period,
    }).encode()
    req = urllib.request.Request(BASE + "/api/run", data=body, headers={"Content-Type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=180) as r:
            return json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        return json.loads(e.read().decode("utf-8"))


def main():
    env = dict(os.environ, WORKBENCH_PORT=str(PORT), PYTHONIOENCODING="utf-8")
    proc = subprocess.Popen([sys.executable, str(ROOT / "workbench" / "server.py")],
                            stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, env=env)
    results = []

    def check(name, cond, detail=""):
        results.append({"case": name, "pass": bool(cond), "detail": detail})
        print(f"[{'PASS' if cond else 'FAIL'}] {name}" + (f"  -> {detail}" if detail else ""))

    try:
        # 等服务就绪
        ready = False
        for _ in range(60):
            try:
                with urllib.request.urlopen(BASE + "/api/skills", timeout=2) as r:
                    m = json.loads(r.read().decode())
                    ready = True
                    break
            except Exception:
                time.sleep(0.25)
        if not ready:
            check("服务启动", False, "10s 内未就绪")
            raise SystemExit(1)

        check("首页可访问", urllib.request.urlopen(BASE + "/", timeout=5).status == 200)
        check("技能清单全部就绪", m.get("all_available") is True,
              " / ".join(f"{s['entry']}={'OK' if s['available'] else 'FAIL'}" for s in m["skills"]))

        # 1 流水凭证导入（xlsx）
        d1 = post_run("kiki", SAMPLES / "银行流水样例.xlsx")
        check("kiki + xlsx 运算成功", d1.get("ok") is True, str(d1.get("error", ""))[:200])
        if d1.get("ok"):
            labels = [x["label"] for x in d1["metrics"]]
            check("kiki 仪表盘指标齐全", {"流水笔数", "凭证张数", "分录行数", "借贷校验"} <= set(labels), str(labels))
            check("kiki 借贷平衡", any(x["label"] == "借贷校验" and x["value"] == "平衡" for x in d1["metrics"]))
            sh = d1["outputs"][0]["sheets"]
            check("kiki 明细表可预览", len(sh) >= 1 and len(sh[0]["rows"]) > 0, f"sheets={[s['name'] for s in sh]}")
            fr = d1["outputs"][0]["file"]
            with urllib.request.urlopen(BASE + "/api/download?run=" + urllib.parse.quote(d1["run_id"]) + "&f=" + urllib.parse.quote(fr), timeout=20) as r:
                blob = r.read()
            check("导出文件可下载且为 xlsx", blob[:2] == b"PK" and len(blob) > 1000, f"{len(blob)} bytes")

        # 2 金蝶日记账导入（GBK 编码 CSV）
        d2 = post_run("journal", SAMPLES / "银行流水样例_GBK.csv")
        check("journal + GBK csv 运算成功", d2.get("ok") is True, str(d2.get("error", ""))[:200])
        if d2.get("ok"):
            vals = {x["label"]: x["value"] for x in d2["metrics"]}
            check("journal 指标齐全", {"流水总行数", "账户工作簿数", "收入合计", "支出合计"} <= set(vals), str(vals))
            check("journal 产出多个/单个工作簿均可预览", len(d2["outputs"]) >= 1 and len(d2["outputs"][0]["sheets"]) >= 1,
                  f"files={len(d2['outputs'])}")
            check("CSV 已转换为 xlsx", bool(d2["input"].get("converted")), str(d2["input"].get("converted")))

        # 3 收入成本计提（四表工作簿）
        d3 = post_run("accrual", SAMPLES / "计提四表样例.xlsx", period="2026年11月")
        check("accrual + 四表 xlsx 运算成功", d3.get("ok") is True, str(d3.get("error", ""))[:300])
        if d3.get("ok"):
            names = [s["name"] for s in d3["outputs"][0]["sheets"]]
            check("accrual 三表产出", names == ["未开票收入", "未开票成本", "凭证导入模板"], str(names))
            labels = [x["label"] for x in d3["metrics"]]
            check("accrual 仪表盘指标齐全", {"计提期间", "凭证明细行"} <= set(labels), str(labels))

        # 4 异常：缺列
        d4 = post_run("kiki", SAMPLES / "坏样例_缺列.xlsx")
        check("缺列文件返回异常而非崩溃", d4.get("ok") is False and "缺少必要列" in (d4.get("error") or ""),
              (d4.get("error") or "")[:120])
        check("异常带 error_title 供前端提示", bool(d4.get("error_title")), str(d4.get("error_title")))

        # 5 异常：CSV 喂计提
        d5 = post_run("accrual", SAMPLES / "银行流水样例_GBK.csv")
        check("CSV 喂计提被拦截并提示", d5.get("ok") is False and ("CSV" in (d5.get("error") or "") or ".csv" in (d5.get("error") or "")),
              (d5.get("error") or "")[:80])

        # 6 异常：未知入口
        d6 = post_run("nope", SAMPLES / "银行流水样例.xlsx")
        check("未知入口被拦截", d6.get("ok") is False and d6.get("error"), (d6.get("error") or "")[:80])

    finally:
        proc.terminate()
        try:
            proc.wait(timeout=5)
        except Exception:
            proc.kill()

    passed = sum(1 for r in results if r["pass"])
    total = len(results)
    rate = passed / total if total else 0
    print(f"\n冒烟评测: {passed}/{total} 通过 ({rate*100:.1f}%)")
    REPORT.write_text(json.dumps({"at": time.strftime("%Y-%m-%d %H:%M:%S"), "passed": passed,
                                  "total": total, "results": results}, ensure_ascii=False, indent=2), encoding="utf-8")
    return 0 if passed == total else 1


if __name__ == "__main__":
    sys.exit(main())
