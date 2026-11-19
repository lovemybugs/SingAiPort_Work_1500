# codex-office：ARM64 办公容器

唯一 AI Agent 为官方 Codex CLI；办公软件和 Python 库由 Codex 通过 shell/脚本调用。默认 root、`HOME=/root`、`CODEX_HOME=/root/.codex`、工作目录 `/workspace`。镜像不包含业务数据、登录信息或其他 Agent 平台。

## 1. 架构与取舍

- 默认 `node:24.21.0-bookworm-slim`（Node.js 24 LTS、Debian 12/glibc），构建指定 `linux/arm64`。Node 官方提供 ARM64 Bookworm 变体，避免 Alpine/musl 的二进制兼容差异。
- 全局安装 `@openai/codex@0.163.0`，保留 npm optional dependencies，以安装对应架构的原生程序。容器内独立安装，不使用宿主机的 Codex 可执行文件。
- Python 3.11 使用 `/opt/venv`，PATH 已配置，无需 activate；不使用 `--break-system-packages`，避开 Debian PEP 668。
- 安装 Writer/Calc/Impress、Pandoc、Poppler、Noto CJK、DejaVu、Liberation。无桌面、无 X server、无 Java/JRE；普通 Office→PDF 不要求 Java，依赖宏、数据库或 Java 的扩展不在本次范围。
- `MPLBACKEND=Agg` 和 `SAL_USE_VCLPLUGIN=svp` 用于无图形环境；UTF-8 locale 使用系统自带 `C.UTF-8`。
- apt 使用 `--no-install-recommends` 并在同层清缓存；Python 只接收 wheel，无对应 ARM64 wheel 时明确失败，避免现场编译科学计算库。
- 大体积系统依赖层在前，Codex、Python requirements 和测试脚本分别分层。只修改脚本不会重装依赖。
- 浏览器不进入基础镜像；可选扩展见第 10 节。

**可重复构建边界**：Node 标签、Codex 和 Python 直接依赖固定版本；Debian 仓库、镜像标签对应 digest、Python 传递依赖仍可能变化。因此这是可重复执行的构建工程，不承诺逐字节一致。构建后保存镜像 digest、`dpkg-query -W`、`pip freeze`；严格复现还需固定基础镜像 digest、Debian snapshot、全部传递依赖及哈希，并保留制品。本工程没有伪造未经解析的 lock 文件。Python 解析结果自动保存在 `/opt/codex-office/requirements.resolved.txt`。

## 2. 验证状态与资源预算

已完成：文件静态检查；当前执行环境 `uname -m` 为 `aarch64`；本地 Codex 0.163.0 的帮助命令核对；官方 Node/Playwright ARM64 支持文档核对。

**未验证**：Docker 镜像构建、镜像 manifest 拉取、ARM64 Python wheel 完整解析、容器冒烟测试、登录、模型任务及 Playwright 运行。当前执行环境访问 Docker socket 返回 permission denied，shell 访问 npm registry 出现 DNS 解析失败。浏览器检索可用不代表构建进程网络可用。

首次构建粗略预算（非实测）：下载约 **1–3 GB**，最终镜像约 **2–5 GB**；含解包和 Docker 构建缓存建议预留 **8–12 GB** 磁盘、至少 **2 GB** 可用内存（建议 4 GB 以上）。可选 Chromium 可能额外下载数百 MB、占用约 0.5–1.5 GB。实际以仓库版本、缓存和依赖为准。

本次未执行 `docker build`，未删除任何现有镜像、容器或项目文件。下列操作由用户确认资源后在宿主机执行。

## 3. 构建与架构检查（宿主机）

```bash
cd /root/Work/projects/codex_office
uname -m                              # 预期 aarch64
docker version                       # Client 和 Server 都应可访问
docker info --format '{{.Architecture}} {{.DockerRootDir}}'
df -h /var/lib/docker                 # 如 DockerRootDir 不同，替换此路径
docker system df
docker manifest inspect node:24.21.0-bookworm-slim

# 确认资源后再执行；--pull 检查基础镜像更新，保留可复用构建层
docker build --pull --platform linux/arm64 -t codex-office:local .
docker image inspect codex-office:local --format '{{.Os}}/{{.Architecture}} {{.Size}}'
docker run --rm --platform linux/arm64 codex-office:local uname -m
docker run --rm --platform linux/arm64 codex-office:local codex-office-smoke-test
```

冒烟测试无需登录或模型调用，只在临时目录写入文件；检查全部 Python 库、DOCX/XLSX/PPTX 创建及读取、三种格式转 PDF、中文文本提取、PDF 渲染和 Pandoc。字体排版质量仍需人工查看真实业务样本。`--rm` 只移除此命令新建的临时测试容器。

可覆盖版本，但应重新验证：

```bash
docker build --platform linux/arm64 \
  --build-arg NODE_IMAGE=node:24.21.0-bookworm-slim \
  --build-arg CODEX_VERSION=0.163.0 -t codex-office:local .
```

在 x86 主机交叉构建需要 Buildx/QEMU；目标 ARM64 宿主机原生构建不需要模拟器。不要误构建 amd64 后靠模拟器长期运行。

## 4. 创建长期运行容器及挂载（宿主机）

```bash
# --mount 对不存在的源目录会报错；先确认，避免误用空目录
test -d /root/Work/projects/C4
docker volume create codex-office-auth
docker run -d \
  --name codex-office \
  --platform linux/arm64 \
  --init \
  --restart unless-stopped \
  --mount type=bind,source=/root/Work/projects/C4,target=/workspace/C4 \
  --mount type=volume,source=codex-office-auth,target=/root/.codex \
  codex-office:local sleep infinity
docker ps --filter name=codex-office
docker inspect codex-office --format '{{json .Mounts}}'
docker exec -it -w /workspace/C4 codex-office bash
```

绑定挂载默认读写。C4 只在运行时出现，没有 COPY 到镜像，也未在 Dockerfile 写死路径。命名卷保存 Codex 配置、认证和会话；宿主机已有登录不会自动复制。未挂载 Docker socket、宿主机根目录，也不需要特权容器或暴露端口。`--init` 回收子进程，PID 1 后台运行 `sleep infinity`。

容器 root 在常规 Docker 配置下创建的业务文件通常归宿主机 root 所有；启用 user namespace/rootless 时映射会不同。root 可以读写挂载的 C4，也可以修改认证卷，重要数据应已有备份。

验证读写（容器内，仅创建并清理一个唯一临时文件）：

```bash
id
pwd
probe=$(mktemp /workspace/C4/.codex-office-rw.XXXXXX)
printf 'mount write OK\n' > "$probe"
cat "$probe"
rm -- "$probe"
```

## 5. 设备码登录与持久化（容器内）

```bash
chmod 700 /root/.codex
codex -c 'cli_auth_credentials_store="file"' login --device-auth
codex login status
```

按终端提示，在自己电脑的浏览器打开验证地址并输入一次性代码。这里显式选择文件凭据存储，以便登录结果落在 `/root/.codex` 命名卷；不要求容器安装浏览器。不在 Dockerfile 登录，不在构建参数传入密钥，不展示 `auth.json`。设备码登录可能需要在 ChatGPT 安全设置启用，组织策略也可能限制它；以账户实际提示为准。登录持久化不代表凭据永不过期。

## 6. Codex 交互、无人值守与工具调用

普通交互（容器内）：

```bash
cd /workspace/C4
codex --sandbox workspace-write --ask-for-approval on-request
```

非交互（宿主机执行，输出结果写入 C4）：

```bash
docker exec -w /workspace/C4 codex-office \
  codex --ask-for-approval never exec --sandbox workspace-write \
  --skip-git-repo-check \
  -o /workspace/C4/codex-last-message.txt \
  '检查当前目录的办公文件，将文件清单写入 inventory.csv；不要修改原文件。'
```

`--skip-git-repo-check` 适用于普通业务目录，无需为了运行 Codex 强制 git init。`never` 表示不等待人工审批；权限不足会返回失败，不会自动获得更多权限。`workspace-write` 允许工作目录写入，但系统安装及外网访问可能受限。0.163.0 不再支持旧示例中的 `--full-auto`，版本变化时先运行 `codex --help`、`codex exec --help`。

如果你明确希望把此 Docker 容器作为权限边界，允许 Agent 自行联网、安装工具并高度自主执行，可以手动选择以下模式：

```bash
# 容器内，高权限交互
codex -C /workspace/C4 --dangerously-bypass-approvals-and-sandbox

# 容器内，高权限非交互
codex exec -C /workspace/C4 --skip-git-repo-check \
  --dangerously-bypass-approvals-and-sandbox \
  '读取本目录数据，在 outputs 中生成中文分析报告和图表，并验证输出文件可打开。'
```

此模式关闭 Codex 的审批和内部沙箱，Agent 拥有容器 root 权限，能修改 C4 和认证卷；Docker 挂载权限仍然有效。不要将未知文档中的指令当作授权。这里只提供可选命令，不默认启用。

**工具安装和 Agent 真正可调用是两回事**：可执行文件必须在 PATH、Python 必须使用 `/opt/venv/bin/python`，还取决于 Codex shell 执行权限、模型访问、网络及任务指令。办公库没有自动变成独立的 MCP 工具。可在任务中明确要求“用 python-docx/openpyxl 生成文件，用 LibreOffice 转 PDF，用 pdfinfo/pdftotext 验证”。不需要引入第二个 Agent 平台。先完成本地冒烟测试，再运行一个真实 Codex 任务，才能验证端到端链路。

## 7. 办公与中文渲染（容器内）

```bash
python -m pip list
fc-match 'Noto Sans CJK SC'
fc-list :lang=zh
mkdir -p /workspace/C4/outputs
lo_profile=$(mktemp -d /tmp/lo-profile.XXXXXX)
libreoffice "-env:UserInstallation=file://$lo_profile" --headless \
  --convert-to pdf --outdir /workspace/C4/outputs /workspace/C4/input.docx
rm -rf -- "$lo_profile"
pdfinfo /workspace/C4/outputs/input.pdf
pdftotext /workspace/C4/outputs/input.pdf -
pdftoppm -f 1 -singlefile -scale-to 1200 -png \
  /workspace/C4/outputs/input.pdf /workspace/C4/outputs/preview
```

将 `input.docx` 替换成实际文件，也可使用 xlsx/pptx。独立 UserInstallation 防止并发 profile 锁冲突；每个并发进程分配单独目录。LibreOffice 有时转换失败仍返回 0，必须检查输出是否存在且能读取，避免把旧 PDF 当成新结果。复杂版式和 Microsoft Office 可能不同，需人工检查。

matplotlib 必须显式选择中文字体：

```python
import matplotlib.pyplot as plt
plt.rcParams['font.sans-serif'] = ['Noto Sans CJK SC']
plt.rcParams['axes.unicode_minus'] = False
```

DOCX/PPTX 应显式设置东亚字体；ReportLab 默认 Helvetica 不含中文，需注册支持中文的字体（冒烟测试使用内置 CID 字体 `STSong-Light`，跨阅读器一致性需额外验证；需要嵌入字体时提供可嵌入的中文 TTF）。Poppler 不是 OCR，引入扫描件识别需另装 OCR 工具。Pandoc 可生成 DOCX，直接生成 PDF 还需要 PDF 引擎；本镜像推荐 DOCX→LibreOffice→PDF，不含 TeX。

后续安装工具可直接以容器 root 执行 `apt-get update && apt-get install -y --no-install-recommends <包名>` 或 `python -m pip install <包名>`；长期依赖应固化进 Dockerfile/requirements，否则删除容器就丢失。

## 8. 退出、重进、停止和重建

容器 shell 内执行 `exit` 只退出本次 exec，后台容器继续运行。宿主机命令：

```bash
docker exec -it -w /workspace/C4 codex-office bash
docker exec -it -w /workspace/C4 codex-office codex resume --last
docker stop codex-office
docker start codex-office
docker exec -it -w /workspace/C4 codex-office bash
```

需要删除重建时，先确认任务结束，且所有要保留的结果均在 C4（其他容器路径会丢失）。以下命令仅为操作说明，本次未执行：

```bash
docker stop codex-office
docker rm codex-office
# 再执行第 4 节 docker run，使用相同的 C4 绑定和 codex-office-auth 卷
```

删除容器不删除 C4 和命名卷；不要删除 `codex-office-auth`，否则需重新登录且会话记录丢失。登录仍可能因过期或撤销失效。

重建镜像（先确认磁盘和下载预算）：

```bash
docker build --pull --platform linux/arm64 -t codex-office:next .
docker run --rm --platform linux/arm64 codex-office:next codex-office-smoke-test
# 验证通过后停止并删除旧容器，再用第 4 节命令、镜像 codex-office:next 创建
```

构建新镜像不会更新已存在容器。无需删除旧镜像、无需 `docker system prune`。可导出版本清单供审计：

```bash
docker exec codex-office python -m pip freeze > python-resolved.txt
docker exec codex-office dpkg-query -W > debian-resolved.txt
docker image inspect codex-office:local > image-inspect.json
```

## 9. 常见故障排查（宿主机，除特别标注）

| 现象 | 检查/处理 |
| --- | --- |
| Docker permission denied | `docker version`、`ls -l /var/run/docker.sock`；确认当前会话有宿主机 Docker 使用权限。本次受限环境不能因此执行构建；不通过挂载 socket 到业务容器解决。 |
| 下载或 DNS 失败 | 宿主机 `getent hosts registry.npmjs.org`、`curl -I https://registry.npmjs.org`；容器内 `getent hosts deb.debian.org`、`curl -I https://pypi.org`；检查宿主机、Docker daemon、构建进程各自的 DNS/代理。不要关闭 TLS 校验。 |
| exec format error / 原生包缺失 | `docker image inspect codex-office:local --format '{{.Architecture}}'`；容器内 `uname -m`、`node -p process.arch`、`npm ls -g --depth=0`；确保 arm64 且未省略 optional dependencies。 |
| pip externally-managed-environment | 容器内 `which python`、`python -c 'import sys; print(sys.prefix)'`，应为 `/opt/venv`；使用 `python -m pip`。 |
| wheel 解析失败 | 检查失败包是否提供 CPython 3.11/Linux aarch64 wheel，调整固定版本并重建；不要盲目去掉 binary 限制而触发大规模编译。 |
| C4 为空或不能写 | `docker inspect codex-office --format '{{json .Mounts}}'`；容器内 `id`、`ls -ld /workspace/C4`；宿主机 `ls -ld /root/Work/projects/C4`，检查 SELinux/ACL/user namespace。不要用全局禁用 SELinux 或特权模式修复。 |
| 中文方块 | 容器内 `fc-list :lang=zh`、`fc-cache -f`，确认文档/绘图库显式选中文字体。 |
| LibreOffice 卡住 | 容器内 `pgrep -a soffice`；使用独立 profile、`timeout 120s` 和可写输出目录，检查生成的 PDF。Java 警告不一定影响普通转换。 |
| 登录丢失 | `docker inspect codex-office --format '{{json .Mounts}}'`、`docker exec codex-office codex login status`；确认命名卷目标及 file 凭据存储，必要时重新设备码登录，不打印凭据内容。 |
| Codex 沙箱报权限/内核错误 | 容器内 `codex --version`、`codex --help`，核对宿主内核和内部沙箱能力；如明确接受 Docker 作为唯一隔离边界，可选择第 6 节高权限模式，无需特权容器。 |
| 容器退出/OOM | `docker logs codex-office`、`docker inspect codex-office --format '{{json .State}}'`、`docker stats --no-stream codex-office`。exec 中的任务输出通常在调用终端，sleep 的日志为空属正常。 |
| 磁盘不足 | `docker system df`、`df -h`；评估具体镜像/缓存归属后再手动处理，不自动清理已有资源。 |

## 10. 可选 Playwright / Chromium（未安装、未运行验证）

Playwright 官方系统要求明确列出 Debian 12/13 的 arm64 支持。选择 Playwright 自带的 Chromium，不能把面向 x86 的 Google Chrome 安装包当作 ARM64 方案。

确认额外资源预算后，可在容器内安装（探索用，删除容器后丢失）：

```bash
python -m pip install --only-binary=:all: playwright
python -m playwright install --with-deps chromium
python - <<'PY'
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    browser = p.chromium.launch(headless=True)
    page = browser.new_page()
    page.set_content('<title>ARM64 smoke</title><h1>中文浏览器测试</h1>')
    assert page.title() == 'ARM64 smoke'
    browser.close()
PY
```

如需固化，创建独立扩展 Dockerfile，以 `FROM codex-office:local` 开头，增加上述安装步骤，固定实际验证过的 Playwright 版本并清理 apt 缓存；不要改变基础镜像构建链路。可设置 `PLAYWRIGHT_BROWSERS_PATH=/opt/playwright` 固定浏览器位置。首次安装必须下载匹配版本的浏览器；升级 Python 包后重新安装对应浏览器。浏览器运行时可在第 4 节 docker run 增加 `--shm-size=1g`，不需要 privileged。

默认 root 下 Playwright Chromium 不提供正常非 root 的浏览器沙箱保护，不适合直接处理不可信网页；如果需要此保护，另设计非 root 浏览器进程及相应容器策略。安装 Playwright 只提供 Python API，Codex 仍须有 shell 权限并编写执行脚本；不会自动出现浏览器控制界面或 MCP 服务。

## 官方依据（2026-10-22 查阅）

- [Node 官方镜像架构](https://github.com/nodejs/docker-node/blob/main/architectures) 与 [Node 24 Bookworm slim Dockerfile](https://github.com/nodejs/docker-node/blob/main/24/bookworm-slim/Dockerfile)：ARM64 和基础镜像选择。
- [官方 Codex npm 包](https://www.npmjs.com/package/@openai/codex?activeTab=versions)：0.163.0 及 linux-arm64 发布包。
- [Codex CLI 参数](https://learn.chatgpt.com/docs/cli/reference)、[认证](https://learn.chatgpt.com/docs/auth)、[非交互执行](https://learn.chatgpt.com/docs/non-interactive-mode)：登录、权限和执行方式，另外已核对本地 0.163.0 帮助输出。
- [Playwright Python 系统要求](https://playwright.dev/python/docs/intro#system-requirements)：Debian arm64 支持。支持声明不等同于本工程已运行验证。
