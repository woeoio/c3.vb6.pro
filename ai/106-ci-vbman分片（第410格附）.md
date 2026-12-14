# ci_vbman 分片（第 410 格附）

## 为什么要分片

`ci_vbman.yml` 的 demo 矩阵是 49 个工程串行编译，每工程 11–28 s，合计 8–10 min；
`vbman` job 本身（129 模块 DLL）约 10 min，是固定成本。把矩阵拆成 4 片并行后，
demo 段的理论墙钟降到约 1/4，整条链路由 ~19 min 降到 ~13 min（vbman 仍是长杆）。

## 脚本口径（`scripts/run_vbman_demo_matrix.ps1`）

| 参数 | 含义 |
|---|---|
| `-ShardIndex i -ShardCount n` | 按 **FullName 排序后的下标 % n == i-1** 取片：同一份清单不重不漏；分片内只编译、交回 JSON，**不做基线判定**（单片看不到全量，「基线过期」必然误报） |
| `-AggregateFrom <dir>` | 递归读各分片 JSON，按 demo 去重（重复直接判错），合并后统一做回归/过期判定 |

关键坑：**基线判据以汇总侧为准**。第一次分片实跑时，分片没收到 `-BaselinePath`，
它交回的 `baseline` 字段恒 false，汇总把 7 条已知失败全判成回归（49 工程 / 通过 42 /
回归 7）。修法两条：

1. 分片步骤补 `-BaselinePath tests/vbman_demo_baseline.json`（分片自己的汇总表也标 KNOWN-FAIL）；
2. 汇总合并时**不信任分片字段**，用汇总侧载入的基线表重算 `Baseline`。

## workflow 结构

```
vbman（129 模块 DLL，固定）
  └─ vbman-demo-shard ×4（matrix shard: [1,2,3,4]，fail-fast: false）
       每片: 取 dll/c3 → clone → 物化 DLL → 编译本片 → 上传 vbman-demo-shard-<n>
  └─ vbman-demo（汇总）
       下载全部 shard 产物 → -AggregateFrom 合并判红 → Helloworld 探针/注册/HTTP 环回
```

运行期断言仍只在汇总 job 跑一次（注册/注销保持洁净约定）。

## 读数

| 运行 | 结果 |
|---|---|
| `47619228333`（首跑） | 4 个分片 job 全 success；汇总合并出 49 工程 / 通过 42，但因上述基线字段缺口误报 7 条回归 ⇒ failure |
| 修复后 | 见第 410 格的矩阵复核（期望 49 / 43 / 6，回归 0） |

各分片耗时（首跑）：shard 1/2/3/4 均约 2–4 min（含 clone 与释放），并行总墙钟由
最长分片决定；汇总 job 只做合并 + Helloworld，约 1–2 min。
