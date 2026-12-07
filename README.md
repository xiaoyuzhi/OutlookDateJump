# Outlook 日期跳转（OutlookDateJump）

为经典版 Outlook 日历功能区添加**「跳转日期」大按钮**：点击弹出**年/月/日三下拉框 + 日历点选**的选择窗口，
三处选择彼此联动（天数随年月自动重算、含闰年），确认后日历视图立即跳转。
**只选年/月、不选具体日期时，默认跳到该月 1 号**。
**双击日历上任意日期 = 直接跳转**，无需再点「跳转」按钮。
替代内置「转到日期」对话框只能手动录入、无法快速点选年份的交互。

- 产品名：Outlook 日期跳转
- 作者/版权：xiaoyuzhi (379008610@qq.com) · Copyright © 2026 xiaoyuzhi · 本项目以 [MIT 许可证](LICENSE) 开源
- 技术栈：VSTO 4.0 Add-in（C# / .NET Framework 4.7.2）+ Ribbon XML + WPF + Outlook COM

> **免责声明**：本项目为个人开发的第三方工具，与 Microsoft Corporation 无任何关联，未获 Microsoft 授权、赞助或认可。文中提及的「Microsoft」「Outlook」「Visual Studio」等名称均为 Microsoft Corporation 的商标，仅用于说明兼容性。使用本软件的风险与后果由使用者自行承担。
>
> 本项目包含第三方组件（HandyControl 等），许可信息详见 [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md)。

---

## 支持的 Outlook 版本

| 环境 | 支持情况 |
|------|----------|
| 经典版 Outlook（Windows 桌面版）2013 / 2016 / 2019 / 2021 / 2024 | ✅ 支持 |
| Microsoft 365 桌面版 Outlook（经典通道，x86 / x64） | ✅ 支持 |
| 「新的 Outlook」（New Outlook / MONET 网页内核） | ❌ 不支持（网页内核无 COM/VSTO 通道） |
| Outlook for Mac / Outlook 网页版 (OWA) / 移动端 | ❌ 不支持 |

运行时依赖（安装程序自带引导，缺什么装什么）：

- .NET Framework 4.7.2
- Visual Studio 2010 Tools for Office Runtime（VSTO Runtime 4.0）
- Windows 7 SP1 及以上

> 判断方法：窗口标题栏为蓝色、功能区为传统多行样式即「经典版」；左上角标着「新的 Outlook」的环境无法加载本插件。

---

## 版本号（语义化版本）

本项目遵循 [语义化版本 2.0.0](https://semver.org/lang/zh-CN/)（SemVer）。

**唯一事实来源**：仓库根目录的 [`VERSION`](VERSION) 文件，内容形如 `1.4.0` 或 `1.4.0-rc.1`。
改版本号**只需改这一个文件**，下列各处会自动同步：

| 位置 | 取值 | 说明 |
|------|------|------|
| `AssemblyVersion` | `1.4.0.0` | ClickOnce 要求 4 段数字，故补 `.0` |
| `AssemblyFileVersion` | `1.4.0.0` | 同上 |
| `AssemblyInformationalVersion` | `1.4.0`（含预发布标识） | 弹窗「关于」面板显示的就是它 |
| ClickOnce `ApplicationVersion` | `1.4.0.0` | 决定 `Application Files\OutlookDateJump_1_4_0_0\` 目录名 |
| 安装包文件名 | `OutlookDateJump-v1.4.0-Setup.zip` | 绿色版同理带 `-Portable` |
| 包内 `VERSION` 文件 | `1.4.0` | 便于使用者确认版本 |

版本号如何被解析：csproj 在**求值期**用 MSBuild 的 `System.IO.File::ReadAllText` 读取
`VERSION` 并 `Split` 成三段（见 `OutlookDateJump.csproj` 的 `SemVerMajor/Minor/Patch`），
再由 `GenerateVersionAssemblyInfo` 目标把程序集属性生成到 `obj\Generated\` 下——
所以**不存在「csproj 改了一处、AssemblyInfo 忘了改」**的漂移问题。

> ⚠️ 与 `tools/revision.txt` 区分：那个文件是 **ClickOnce 部署修订号**（单调递增的构建计数），
> 只用于告诉 ClickOnce「这是新构建，请重新部署」，**不是版本号**，不对外展示。

### 何时改哪一段

| 改动 | SemVer 段位 | 示例 |
|------|-------------|------|
| 修复缺陷、不破坏兼容 | `PATCH` | `1.4.0` → `1.4.1` |
| 新增功能、向后兼容 | `MINOR` | `1.4.0` → `1.5.0` |
| 破坏性变更 | `MAJOR` | `1.4.0` → `2.0.0` |
| 发布预演版 | 预发布标识 | `1.5.0-rc.1`（正式版 `1.5.0` 之前） |

---

## 安装与发布

项目提供两个可直接分发的版本，由 `tools/make_packages.py` 一键产出（`dist/` 目录）：

| 版本 | 包名 | 内容 | 适用场景 |
|------|------|------|----------|
| **安装版** | `dist/OutlookDateJump-v<ver>-Setup.zip` | ClickOnce `setup.exe` + `.vsto` + `Application Files` + `安装.cmd` / `Install-ODJ.ps1` + 自签证书 `.cer` + 使用说明 | 分发给普通用户，走标准安装/卸载流程；**升级无需先卸载** |
| **绿色版** | `dist/OutlookDateJump-v<ver>-Portable.zip` | 免安装目录：`|vstolocal` 清单 + DLL + 注册/卸载脚本 + 使用说明 | 免管理员权限、免安装、目录可整体搬移 |

### 安装版（ClickOnce）

| 操作 | 方式 |
|------|------|
| 安装 | 解压后双击 **`安装.cmd`**（推荐）；它会先把载荷复制到固定目录再安装 |
| 升级 | 解压新包，再次双击 `安装.cmd`，**无需先卸载旧版** |
| 卸载 | Windows「设置 → 应用」中卸载「Outlook 日期跳转」 |
| 运行前提 | Outlook 桌面版 + .NET Framework 4.7.2+ + **VSTO Runtime 4.0**；缺 VSTO Runtime 时表现为「装成功但功能区没按钮」 |
| 证书 | 自签名 `CN=OutlookDateJump`；`安装.cmd` 会自动导入当前用户「受信任根 / 受信任发布者」，一般无需手工操作 |

#### 为什么必须用 `安装.cmd` 而不是直接双击 `setup.exe`

**ClickOnce 用「部署清单的绝对 URL」识别产品身份**，实测确认：

```
卸载注册表键名 = SHA256( 部署清单 URL 的小写 UTF-8 )
SHA256("file:///e:/.../outlookdatejump-v1.4.2-setup/outlookdatejump.vsto")
  = 0ACE375B937085AD9B1D94F41A5D75287205131A4120365FCA2E5EC8A2999EB9
```

所以只要安装源路径带版本号（`v1.4.2-Setup` / `v1.4.3-Setup` …），每次升级 URL 就变、
键名随之变，ClickOnce 会把新版本判定成**另一个产品**并拒绝覆盖：

> 由于已经安装了另一版本的自定义项且不能从该位置升级，无法安装该自定义项。
> 若要安装此版本自定义项，请首先使用「添加或删除程序」卸载此程序…

`安装.cmd`（内部是 `Install-ODJ.ps1`）把载荷复制到**固定暂存目录**后再安装：

```
%LOCALAPPDATA%\OutlookDateJump-Deployment\
```

该路径不含版本号、也不随「你把 zip 解压到哪里」变化，于是部署 URL 恒定，
升级直接原地覆盖。

> ⚠️ **一次性迁移**：若你之前用旧方式（直接双击 `setup.exe`，从带版本号的目录）装过，
> 第一次跑 `安装.cmd` 仍会提示「已安装另一版本」。这是因为旧实例的部署 URL 与新固定路径不同。
> 手动卸载一次旧版即可，**此后所有升级都无需再卸载**。

#### 三类安装错误的区分

| 弹窗文案 | 含义 | 处理 |
|---|---|---|
| 「由于已经安装了另一版本…不能从该位置升级」 | 部署 URL 变了（换了安装源路径） | 卸载旧版一次（仅迁移时需要） |
| 「已经安装了一个相同的应用程序…请修改清单版本或卸载」 | **同版本号**重复安装（ClickOnce 不允许同版本覆盖） | 卸载后重装；正常升级到更高版本不会出现 |
| 「证书或其位置不受信任」 | 自签证书未进受信任根 | 双击 `.cer` 导入，或直接重跑 `安装.cmd` |

> `安装.cmd` 不依赖 `VSTOInstaller` 的退出码判断结果（该退出码在同版本重复安装等场景下不可靠），
> 而是**回读注册表中的实际版本**再下结论，因此不会把失败误报成「安装完成」。

### 绿色版（免安装 / 便携）

| 操作 | 方式 |
|------|------|
| 注册 | 右键 `Register-ODJ.ps1` →「使用 PowerShell 运行」；或 `powershell -ExecutionPolicy Bypass -File .\Register-ODJ.ps1` |
| 卸载 | 运行 `Unregister-ODJ.ps1`，再删除整个文件夹 |
| 生效 | 注册后需**完全退出**并重启 Outlook |
| 特点 | 只写 `HKCU`，无需管理员权限；清单用相对 codebase，整个目录可搬到任意路径；移动后重跑注册脚本即可 |
| 信任清单 | 注册脚本会自动把 `.vsto` 加入 VSTO 受信任清单（`HKCU\Software\Microsoft\VSTO\Security\Inclusion`）。**缺这一项 Office 会静默拒绝加载**——功能区没有按钮、事件 ID 45 也不列出该加载项，是「装上了却不生效」最常见的原因。脚本内附 `vsto_inclusion.py` 负责此事（需要 Python） |

> 执行策略提示：若直接运行脚本被系统 ExecutionPolicy 拦下，用上面带 `-ExecutionPolicy Bypass` 的命令即可，无需改系统全局设置。
>
> 目录名保持固定（`OutlookDateJump-Portable`）而不含版本号：VSTO 的受信任清单按**清单路径**记录，
> 目录名每次随版本变化会让旧的白名单条目失效。版本号体现在 zip 文件名与包内的 `VERSION` 文件里。

### 构建与打包

| 操作 | 方式 |
|------|------|
| 重新构建 + ClickOnce 发布 | 双击 `OutlookDateJump/build_publish.cmd`（自动定位 MSBuild、递增 `tools/revision.txt` 部署修订号，无需开发者命令提示符） |
| 生成两个分发包 | `python tools/make_packages.py`（需先跑过 build_publish.cmd） |
| 编译检查 | `tools/compile_check.cmd`（输出到 `obj\scratch\`，不触碰被 Outlook 锁定的 `bin\Release`） |
| 发布产物 | `OutlookDateJump/bin/Release/app.publish/`（setup.exe + OutlookDateJump.vsto） |
| 发布到 Releases | `python tools/release.py`（预演）/ `python tools/release.py --publish`（正式发布） |

构建即自动注册到当前用户 Outlook（HKCU，LoadBehavior=3），重启 Outlook 即生效；
正式安装包供其他机器部署（首次启动弹出信任提示时点「安装」）。

### 发布到 GitHub / Gitee Releases

`tools/release.py` 一条命令完成两个平台的发版，**幂等**——重复运行不会重复建 Release 或重复传资产：

```bash
python tools/release.py             # 预演：校验资产/tag/令牌，不产生任何变更
python tools/release.py --publish   # 真正发布
python tools/release.py --publish --platform gitee   # 只发一个平台
```

它做的事：

1. 读 `VERSION` 推导 tag（默认 `V1.4.3`，可用 `--tag-prefix v` 改小写）
2. 从 `CHANGELOG.md` 抽出对应版本那一节，作为 Release 说明
3. 校验 `dist/` 下两个 zip 存在、非空、可正常解压
4. 创建并推送 tag（已存在则复用，**绝不移动已发布的 tag**）
5. 创建 Release（已存在则复用）+ 上传资产（同名则跳过）

令牌来源（按优先级）：

| 平台 | 环境变量 | 兜底 |
|------|----------|------|
| GitHub | `GITHUB_TOKEN` / `GH_TOKEN` | git 凭据管理器（本机已 `git push` 过即可用） |
| Gitee | `GITEE_TOKEN` | 无——凭据管理器里存的是**登录密码**，而 Gitee API 只认 Personal Access Token |

> GitHub token 需 `repo` 权限；Gitee token 在 <https://gitee.com/profile/personal_access_tokens> 生成，需 `projects` 权限。
> 脚本只从环境变量/凭据管理器读取令牌，**不写入任何文件**，输出里仅显示前 4 位与长度。

发布前要求工作区干净（避免把未提交改动发出去）；`--publish` 时不干净会直接拒绝。

---

## 系统架构图

```mermaid
flowchart LR
    U([用户]) -->|点击| BTN[功能区按钮<br/>转到<br/>Ribbon XML]
    SETUP[ClickOnce 安装包<br/>setup.exe] -->|部署注册| VSTO[[VSTO 运行时<br/>清单加载 · 宿主注入]]
    VSTO -->|宿主加载| TA[ThisAddIn / Globals<br/>Application 绑定]
    TA -->|提供回调对象| CB[Ribbon1<br/>onAction / getEnabled / loadImage]
    BTN -->|onAction| CB
    CB -->|ShowDialog| WPF[DatePickerWindow<br/>年/月/日下拉 + 日历联动]
    WPF -->|SelectedDate| CB
    CB -->|CalendarView.GoToDate| OL[(经典 Outlook<br/>Explorer / CalendarView)]
```

交互版：[docs/diagrams/architecture.html](docs/diagrams/architecture.html)

## 功能区入口

**单一大按钮**，仅在日历文件夹中可用：

| 属性 | 值 |
|------|-----|
| 位置 | **日历模块的「开始」选项卡** → 「跳转」组，`insertBeforeMso="GroupCalendarNew"`（落在「新建」组之前） |
| 按钮 | `label="跳转日期"` · `size="large"` · 32×32 满格大图标 |
| 实测尺寸 | **42×76**，与内置「今天 / 天 / 周 / 月」等大按钮完全一致 |
| 组标题 | **必须非空**（`label="跳转"`） |

> 两条硬约束（都是实测踩出来的）：
> 1. **`<group label="">` 会让整个组不渲染**——按钮彻底消失，功能区里找不到自定义组。
> 2. **按钮不能叫「转到日期」**：Outlook 自带同名命令（「转到」组里的小按钮，点开是 304×177 的系统对话框），重名会让用户看到两个同名按钮，自动化也无法区分。改用唯一的「跳转日期」。

## 选择窗口（HandControl 美化）

界面基于 **HandControl 3.5.1**（国产 WPF UI 组件库，MIT 协议，零依赖，net472 目标框架）：

- **HandControl 自绘标题栏**（`hc:Window` + `NonClientAreaContent`）：40×40 圆角图标底板 + 32×32 清晰图标 + 21px 半粗标题 + 系统级关闭按钮
  - 系统标题栏的 16×16 小图标与小标题**已全部去掉**（不再设置 `this.Icon`），标题区只剩一处大图 + 一处大标题（UIA 实测：标题文本元素恰好 1 个，高 28px）
- 年/月/日三个 **HandControl ComboBox**，随窗口宽度自适应拉伸，17px 字号
- 日历置于圆角描边卡片内，**填满窗体剩余空间**（实测 568×558，占窗体 91.6% × 77.5%）
- 今天 / 跳转 / 取消 三按钮（96×38，17px），主题主色样式
- **双击日历任意一天 = 直接跳转**，无需再点「跳转」
- **日号的两种来源**（`_dayPinned` 标志区分）：
  - 只改了年/月、没碰「日」下拉也没点日历 → 落到**该月 1 号**
  - 显式选过日（点「日」下拉或点日历某天）→ 之后改年/月**保留该日号**，跨月时夹紧到月末（如 31 日切到 2 月变 28/29 日）
  - 打开窗口时的「默认定位今天」不算用户选了日，因此首次改年/月仍按 1 号处理

主题加载（在 `WpfHelper` 创建 WPF Application 时合并进 `Application.Resources`）：

```csharp
pack://application:,,,/HandyControl;component/Themes/SkinDefault.xaml   // 皮肤（颜色变量）
pack://application:,,,/HandyControl;component/Themes/Theme.xaml          // 控件样式
```

> HandControl 的 `HandyControl.dll` 会随 ClickOnce 安装包一起分发（`Application Files/.../HandyControl.dll.deploy`），无需用户另行安装。

## 流程图

```mermaid
flowchart TD
    A[用户在日历视图] --> B[点击功能区按钮<br/>getEnabled 校验日历文件夹]
    B --> C[OnDateJump 回调]
    C --> D[弹出选择窗口<br/>年/月/日下拉 + 日历]
    D -->|点「取消」| X[关闭窗口 · 直接返回]
    D -->|点「跳转」| E[SelectedDate 返回]
    E --> F[取 Explorer.CurrentView]
    F --> G[CalendarView.GoToDate]
    G --> H[日历定位到目标日期]
```

交互版：[docs/diagrams/workflow.html](docs/diagrams/workflow.html)

## 时序图

```mermaid
sequenceDiagram
    participant U as 用户
    participant R as 功能区
    participant C as Ribbon1
    participant W as 选择窗口
    participant O as Outlook COM
    U->>R: 点击「跳转日期」
    R->>C: onAction(control)
    C->>O: ActiveExplorer()
    O-->>C: Explorer 引用
    C->>W: ShowDialog(初始=今天)
    W-->>U: 显示年/月/日与日历
    U->>W: 选择目标日期（三处联动）
    W-->>C: DialogResult=true · SelectedDate
    C->>O: CalendarView.GoToDate(date)
    O-->>U: 日历定位到目标日期
```

交互版：[docs/diagrams/sequence.html](docs/diagrams/sequence.html)

## 数据流图

```mermaid
flowchart LR
    subgraph 输入源
        CLOCK[系统时钟<br/>DateTime.Today]
        INPUT[用户选择<br/>年/月/日下拉 · 日历点选]
    end
    subgraph 加载项处理
        INIT[初始选中值<br/>窗口打开定位今天]
        PICK[联动校验<br/>DaysInMonth 闰年天数]
    end
    subgraph COM调用
        SEL[SelectedDate<br/>DateTime 返回值]
        GO[CalendarView.GoToDate]
    end
    subgraph 视图状态
        VS[(日历视图日期状态)]
    end
    CLOCK -->|今天日期| INIT -->|默认选中| PICK
    INPUT -->|选择事件| PICK
    PICK -->|合法日期值| SEL -->|date 参数| GO -->|视图定位| VS
```

交互版：[docs/diagrams/dataflow.html](docs/diagrams/dataflow.html)

## 生命周期图

```mermaid
stateDiagram-v2
    [*] --> 已安装 : setup.exe · vstolocal
    已安装 --> 信任校验 : 清单签名 · InclusionList
    信任校验 --> 程序集加载 : 通过
    信任校验 --> 未信任被禁用 : 拒绝信任
    程序集加载 --> 功能区就绪 : LoadBehavior=3<br/>GetCustomUI 注册
    程序集加载 --> 未信任被禁用 : 加载失败
    未信任被禁用 --> 程序集加载 : 重新信任后重试
    功能区就绪 --> 空闲
    空闲 --> 弹窗中 : 点击按钮
    弹窗中 --> 空闲 : 跳转/取消
    空闲 --> 已卸载 : Outlook 退出
```

交互版：[docs/diagrams/lifecycle.html](docs/diagrams/lifecycle.html)

---

## 核心原理

Outlook 对象模型提供 `View.GoToDate(DateTime)`。必须取 **`Explorer.CurrentView`**（而非 `Folder.CurrentView`）才能生效：

```csharp
var view = explorer.CurrentView as Outlook.CalendarView;
if (view != null) view.GoToDate(date);
```

## 关键实现要点（踩坑记录）

1. **Outlook 功能区 XML 不支持 `<ribbon>` 下单 `<tab idMso=...>` 简写**（Word/Excel 无此限制），会被静默忽略；必须写 `<ribbon><tabs><tab idMso="TabCalendar">…</tabs></ribbon>`。
2. **`getImage` 回调在 Outlook Explorer 功能区可能不被调用**（onLoad/onAction/getEnabled 正常时仍失灵）；改用 `<customUI loadImage="回调">` + 控件 `image="资源名"` 通道，回调签名 `IPictureDisp 回调名(string imageName)`。
3. **AxHost.GetIPictureDispFromPicture 是 protected**，须经 AxHost 子类调用（`PictureDispConverter : AxHost` 模式），反射 Public 找不到。
4. **功能区图标必须无 alpha 通道**：32bppArgb 位图转 IPictureDisp 后会被 Office 按全透明渲染（图标隐形）；用 `Format32bppRgb` + 白底缩放到 32×32。
5. **VSTO 加载项里弹 WPF 窗口**：`Application` 每 AppDomain 只能 `new` 一次，且必须设置 `ShutdownMode = OnExplicitShutdown`——默认 `OnLastWindowClose` 会在弹窗关闭时关掉 Outlook 主线程的 WPF Dispatcher（不可重启），之后弹窗永远静默失败。
6. **构建环境**：需 VS 2022 并安装「Office/SharePoint 开发」工作负载（VS 2026 已移除该工作负载，无法编译 VSTO）。
7. **Outlook 功能区布局限制**（实测）：
   - 组级 `insertBeforeMso` 只对部分内置组生效（`GroupCalendarNew` 有效）。
   - **`<group label="">` 空组标题 → 整个组不渲染**，按钮彻底消失（最隐蔽的坑）。
   - **按钮名不能与内置命令重名**：`label="转到日期"` 会与 Outlook 自带的同名命令冲突，用户看到两个同名按钮。
   - `autoScale="false"` 是反模式：Office 只能压扁按钮宽度，导致标签逐字竖排；应设 `autoScale="true"`。
   - 自定义组被压到约 42~58px 时，`size="large"` 的按钮尺寸是 **W=42 H=76**（与内置「今天/天/周/月」完全一致），`H > W` 属正常大按钮形态，不是竖排。
   - 验证 UI 布局用 UI Automation 读 `BoundingRectangle`，不要靠截图。
8. **「点两次才跳转」的真正成因与最终解法**（多轮排查结论）：
   - **成因一：跳转发生在模态消息循环里**。`ShowDialog()` 返回前 Outlook 仍在模态收尾，此时 `GoToDate` 会被静默丢弃。
   - **成因二：按键点击被用于"激活窗口"**。弹窗未取得前台焦点时，第一次真实鼠标点击被 Windows 吃掉，按钮 handler 根本不会进。
   - **成因三：在模态期间调用 `explorer.Activate()`**——owner 窗口被禁用，必然失败，还会抢走弹窗焦点。
   - **成因四：`Marshal.ReleaseComObject(explorer.CurrentView)`**——Outlook 跨调用复用该 RCW，提前释放后再取会拿到失效对象，典型症状就是"第一次无效、第二次才生效"。
   - **最终架构**：点「跳转」只做两件事（记录 `SelectedDate` + `DialogResult = true`），**点击路径里零 COM 调用**，窗口立刻关闭；跳转由宿主在 `ShowDialog()` 返回后执行——先立即跳一次，再用 **WinForms Timer** 补 3 拍（`80ms`）兜底。同时用 `Owner = Outlook 主窗口` + `AttachThreadInput` 强制前台，消除激活点击。
   - 重试定时器必须用 **WinForms Timer**（Win32 消息循环驱动）——WPF `DispatcherTimer` 在模态关闭后 Dispatcher 不再泵消息，根本不触发。
   - 跳转顺序：**先 `Apply()` 再 `GoToDate()`**（反过来会把视图重置回原位）。
   - 客观验证方式：读日历视图标题按钮的 UIA Name（含「事件总数」锚点），例如 `后退,月视图, 2026年 10月 ，23 事件总数` → 跳转后变成 `2026年 12月`。
9. **HandControl 3.5.1 集成**：
   - XAML 命名空间 `https://handyorg.github.io/handycontrol`；**没有 `hc:Button`**（按钮用原生 `Button` + 主题默认样式）。
   - 根元素换成 `hc:Window` 后，代码隐藏基类必须同步为 `HandyControl.Controls.Window`，否则 CS0263「分部声明基类不一致」。
   - 主题资源实际是 `HandyControl.g.resources` 里的 BAML（`themes/skindefault.baml`、`themes/theme.baml`）。
10. **「每次升级都要先卸载旧版」的成因与修复**（v1.4.3）：
    - 成因：ClickOnce 用**部署清单的绝对 URL** 识别产品身份，
      `HKCU\Software\Microsoft\Windows\CurrentVersion\Uninstall\<键名>` 的键名
      = `SHA256( URL 的小写 UTF-8 )`（已实测反推验证）。
      旧安装包解压目录带版本号（`OutlookDateJump-v1.4.2-Setup`），升级到 v1.4.3 时
      URL 变化 → 键名变化 → ClickOnce 视为两个不同产品 → 报
      「已经安装了另一版本的自定义项且不能从该位置升级」。
    - 修复：`make_packages.py` 把解压目录固定为 `OutlookDateJump-Setup`（不含版本号），
      并附 `Install-ODJ.ps1` / `安装.cmd`：先把载荷复制到固定目录
      `%LOCALAPPDATA%\OutlookDateJump-Deployment\` 再从那里安装，
      使部署 URL 与「用户解压到哪里」解耦，升级可直接原地覆盖。
    - 版本号仍体现在 zip 文件名、包内 `VERSION`、清单 `ApplicationVersion`。
    - 副作用提醒：**改 `.ps1` 必须写 UTF-8 BOM**。Windows PowerShell 5.1 对无 BOM
      的 .ps1 按 ANSI(GBK) 解析，中文注释/字符串会乱码并吃掉引号，导致脚本语法错乱
      （本次实测踩到，表现为 `$stage` 莫名变 null）。

## 零编译替代版

`OutlookDateJump.ps1` 是功能等同的 PowerShell 版（WPF 内联 XAML + COM 跳转，无需安装任何东西），
适合无法安装加载项的机器；桌面快捷方式 `Outlook日期跳转.cmd` 一键启动。

> 与「绿色版」的区别：绿色版是**真正的加载项**（功能区里有「跳转日期」按钮），
> 只是免安装；本 PowerShell 版是独立小工具（不驻留功能区，需手动启动窗口）。

## 项目结构

```
OutlookSelectDate/
├── OutlookDateJump.ps1        零编译 PowerShell 版（双击即用，功能等同）
├── README.md                  本文档
├── LICENSE                    MIT 许可证
├── THIRD-PARTY-NOTICES.md     第三方组件许可声明（HandyControl 等）
├── Calendar.png               功能区按钮/弹窗标题栏图标源图（AI 生成）
├── LOGO.png                   产品 logo 源图（AI 生成，PowerShell 版窗口图标）
├── lib/
│   ├── HandyControl.dll       WPF 组件库（csproj 以相对路径引用，克隆即可编译）
│   └── HandyControl-LICENSE.txt   HandyControl 的 MIT 许可证全文
├── OutlookDateJump.cer         自签名代码签名证书（**仅公钥**，供用户导入以信任安装包）
├── tools/
│   ├── build_publish.cmd      一键构建 + ClickOnce 发布（正式产物）
│   ├── compile_check.cmd      编译检查（输出到 obj\scratch，不碰 bin\Release）
│   ├── make_packages.py       产出「安装版 + 绿色版」两个分发 zip（dist/）
│   │                          安装版解压目录名**不含版本号**（OutlookDateJump-Setup），
│   │                          并生成 Install-ODJ.ps1 / 安装.cmd（固定暂存目录安装）
│   ├── release.py             发布到 GitHub / Gitee Releases（读 VERSION + CHANGELOG，幂等）
│   ├── vsto_inclusion.py      VSTO 受信任清单（Inclusion List）增删工具
│   ├── make_icon.ps1          由 Calendar.png 生成 64×64 CalendarIcon.png
│   ├── verify_uia.py          无头验证：UIA 触发按钮 + 实测弹窗
│   ├── verify_combos.py       无头验证：三下拉滑动窗口 ±5 行为
│   ├── verify_calendar_ribbon.py  无头验证：切日历模块 -> 找按钮 -> 开弹窗量尺寸
│   ├── verify_version_label.py    无头验证：弹窗标题栏显示的版本号 == VERSION 文件
│   ├── close_leftover_dialogs.py  清理残留的 Outlook 模态对话框（挡住后续测试）
│   ├── diag_ribbon.py         诊断：列出功能区按钮 / 命中「跳转日期」
│   ├── diag_tabs.py           诊断：列出功能区选项卡与模块入口
│   └── revision.txt           ClickOnce 部署修订号（单调递增的构建计数，非版本号）
├── VERSION                    语义化版本号（SemVer，唯一事实来源，如 1.4.0）
├── OutlookDateJump.sln        解决方案
├── poc_gotodate.ps1           GoToDate 早期概念验证脚本
├── docs/
│   ├── diagrams/              5 张交互式 HTML 图（架构/流程/时序/数据流/生命周期）
│   └── archify/               图的 JSON 源与渲染日志
└── OutlookDateJump/           VSTO 工程
    ├── OutlookDateJump.csproj
    ├── ThisAddIn.cs / ThisAddIn.Designer.cs / .Designer.xml   入口与运行时管线
    ├── Ribbon1.cs / Ribbon1.xml                                功能区回调与 XML
    ├── RibbonImageHelper.cs                                    图标 → IPictureDisp
    ├── DatePickerWindow.xaml(.cs)                              年/月/日 + 日历选择窗口
    ├── WpfHelper.cs                                            WPF 宿主（Application 复用）
    └── build_publish.cmd                                       一键构建 + ClickOnce 发布
```
