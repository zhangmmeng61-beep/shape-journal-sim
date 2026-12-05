# Shape Journal — 重复测量的最小可检测变化（仿真实验）

个人期末报告（CDT501）的计算型实验：不改动 Shape Journal 原型，只用它的测量引擎，
在参数化合成躯干上回答一个问题——**重复测量时，腰围的最小可检测变化（MDC）是多少，
现有"每次重新找最窄处"的带位规则会不会在体形变化时自己漂移。**

所有数字都是本目录脚本真实算出来的，没有手工填写的结果。

## 环境与依赖

| 项 | 版本 / 路径 |
|---|---|
| Python | 3.13.18（仅需 numpy） |
| Node.js | v22.23.2 |
| 测量引擎 | 仓库 clone：`C:\Users\zhang\Doubao\chats\2026-11-30\new-chat\shape-journal`（commit `a0ba6c8`） |
| GPU / 模型权重 | **不需要**（不跑视频重建，只调用几何测量部分） |

引擎本体是 `body_measurement/viewer_assets/src/surface_measurement.js`，
`engine/sections.mjs` 用一次 Node 进程批量调用它的 `meshPlaneSection`（截面）与
`circumferenceFits`（凸包周长），因此每批上百个截面只需一次进程启动。

## 复现

```powershell
cd C:\Users\zhang\Doubao\chats\2026-12-01\new-chat\shape-journal-sim
python sim\run_all.py                 # 默认自动定位 clone
# 或显式指定仓库位置
python sim\run_all.py --repo "D:\path\to\shape-journal"
```

输出写入 `out/`：`e1_sensitivity.csv`、`e2_tape_shift.csv`、`e3_mdc.csv`、`results.md`
与四张图（`.svg` 为矢量原图，`.png` 为等尺寸位图，可直接插入 Word）。

## 实验设计

躯干模型见 `sim/torso.py`：横截面为超椭圆（指数 2.4），半宽/半深随高度按抛物线变化，
腰部（y = 250 mm）是唯一最窄处；腰部周长约 777 mm，臀围约 901 mm，胸围约 910 mm。
平面切割高度统一加 0.13 mm 偏移，避免平面与网格环共面。

**E1 带位敏感性**：在臀、腰、胸三个部位各扫 ±50 mm（步长 5 mm，21 个截面），
用引擎结果对高度求导，分别报告 ±2 cm 与 ±5 cm 窗口内的最大灵敏度，
并与超椭圆的解析周长对比，得到引擎的数值精度。

**E2 带位漂移**：构造 0–8 cm 的腰围收缩序列（区域性减脂模型：脂肪主要在中腰下方
40 mm 处流失，向髋部与肋架衰减）。每一级分别用三种规则取读数：

- `adaptive`（小组规则）：在 80–470 mm 之间按最窄周长选层；分别用 5 mm 细扫描与
  小组原样的 16 步扫描（步距 26 mm）
- `anchored`：锁定首次到访（16 步规则）选出的 260 mm 平面

真值定义为**解剖腰部高度（250 mm）处的周长**，随形变序列变化。

**E3 最小可检测变化**：由 E1 的灵敏度与 5 mm 放置标准差合成
σ_C = |dC/dh|·σ_h，MDC95 = 1.96·√2·σ_C，再与减脂期周度变化（文献值）比较。

## 主要结果（详见 `out/results.md`）

- **引擎精度**：三个部位误差均在 −0.13 至 −0.17 mm（相对 0.02%），来自 96 段多边形弦长近似。
- **腰部是宽平底**：±2 cm 内 1.36 mm/cm、±5 cm 内 3.25 mm/cm；臀 14.5、胸 12.6 mm/cm。
  因此腰围对带位高度远不如胸、臀敏感。
- **规则确实会漂**：腰围减少 8 cm 的过程中，最窄层从 250 mm 下移到 235 mm（细扫描 15 mm；
  16 步扫描 260 → 235 mm，共 25 mm）。
- **但漂移的代价很小**：adaptive 在 8 cm 变化上多报约 1.27 mm（16 步规则 1.52 mm），
  相对 80 mm 的真实变化约 1.6%–1.9%；anchored 反向少报约 1.80 mm。
  两种规则的差别小于部位选择带来的差别。
- **MDC**：腰部（5 mm 放置）1.9–4.5 mm，足以支持周度跟踪（文献周变化约 5–10 mm）；
  胸部 17–18 mm、臀部 20–23 mm，只支持月度级别。16 步扫描网格本身贡献约 1.5 mm 偏差，
  改为 5 mm 细扫描即可消除。

## 必须如实标注的三点

1. 实验对象是**合成几何**，不是真人，也没有拍摄任何视频；结论只对该参数化躯干成立。
2. 减脂速率是**文献引用**，不是本实验观测。
3. 小组报告中的 0.391 mm / 0.531 mm、90.00 与 92.50/92.70 cm、143 s→23 s 等数字是
   **继承的 baseline**，不是本实验产出。

## 目录

```
shape-journal-sim/
├─ engine/sections.mjs   调用小组引擎的 Node 桥（meshPlaneSection + circumferenceFits）
├─ sim/torso.py          参数化躯干与解析周长
├─ sim/runner.py         定位仓库、批量调用引擎
├─ sim/e*.py             （逻辑集中在 run_all.py 的 e1_/e2_/e3_ 函数）
├─ sim/plotsvg.py        无第三方依赖的 SVG 折线图
├─ sim/run_all.py        跑完三个实验并输出表格与图
└─ out/                  CSV、results.md、四张图
```
