# Figure Fit — PowerPoint 加载项

在 PowerPoint 里预览、拖拽并**等比例铺满**当前页上的多张 figure(不裁剪、不变形)。
既能一键"自动铺满"求面积最大解,也能手动拖动每张图、拖右下角手柄等比缩放,再写回幻灯片。

包含文件:
- `manifest.xml` —— 加载项清单(需要改里面的 host URL)
- `taskpane.html` —— 任务窗格本体(自包含,含全部逻辑)
- `figfit-icon-*.png` —— 图标(16/32/64/80/128)
- `relayout_figures.py` —— 命令行版(可选,纯 python-pptx,零安装依赖,最稳)

---

## 一、托管网页(二选一)

Office 加载项的任务窗格必须走 **https**。选最省事的:

### 方式 A:GitHub Pages(推荐,一次配置永久用)
1. 新建一个 public repo,例如 `ppt-figure-fit`。
2. 把 `taskpane.html` 和所有 `figfit-icon-*.png` 传进去。
3. repo 的 Settings -> Pages -> 选 `main` 分支根目录,保存。
4. 几分钟后得到地址,形如 `https://YOURNAME.github.io/ppt-figure-fit/`。
5. 打开 `manifest.xml`,把里面所有 `YOURNAME.github.io/ppt-figure-fit` 替换成你的真实地址。

### 方式 B:本地 https(仅调试用)
```
# 在存放 taskpane.html 的目录下
npx office-addin-dev-certs install          # 生成本机受信任证书
npx http-server -S -C ~/.office-addin-dev-certs/localhost.crt \
                   -K ~/.office-addin-dev-certs/localhost.key -p 3000
```
然后把 manifest 里的 host 改成 `https://localhost:3000`。

---

## 二、Sideload 到 Mac PowerPoint

把 `manifest.xml` 放进 PowerPoint 的 wef 目录:
```
~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef
```
若该目录不存在就手动创建:
```
mkdir -p ~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef
cp manifest.xml ~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/
```
完全退出并重开 PowerPoint。功能区 Home 标签下会出现「Figure Fit / 排布 figure」按钮。

---

## 三、用法

1. 选中含图的那一页,点按钮打开面板。
2. 点「从幻灯片读取」—— 面板里会出现每张图的等比例缩略方块。
   - 读不到图时,勾选「包含所有 shape」再读一次。
3. 选好版面尺寸(16:9 / 4:3)、边距、间距、顶部留白。
4. 点「自动铺满」得到面积最大解;或直接手动拖动、拖右下角手柄缩放。
5. 满意后点「应用到幻灯片」写回。

---

## 四、已知限制(务必先看)

- **未经端到端测试。** 我没有 PowerPoint 环境实测,以下 API 依赖较新版本:
  `getSelectedSlides()`、`PowerPoint.ShapeType.image`、以及对 shape 的
  `left/top/width/height` 写入。需要 **Microsoft 365 版 PowerPoint(Mac)**,
  一次性买断的 2019/2021 可能 API 不全。若某个调用报错,面板底部会显示具体报错信息。
- **版面尺寸靠手选。** Office.js 没有稳定暴露幻灯片尺寸,所以用下拉框指定,
  不是自动读取。选错会导致铺满比例不对。
- **宽高比来源。** 面板用的是图在幻灯片上"当前显示"的宽高比。如果某张图之前
  被手动拖变形了,这里不会自动矫正。要按原图真实比例矫正,请用命令行版加
  `--native-aspect`(它直接读嵌入图片的像素尺寸)。
- **布局是"行式"。** 自动铺满只在保序前提下把图切成若干行,不做任意 2D 装箱。
  对论文 figure panel 通常正合适;个别极端竖长图想单独占一列需手动拖。

## 五、如果加载项跑不起来

命令行版 `relayout_figures.py` 不依赖 PowerPoint 应用,只用 python-pptx 直接改文件,
最稳:
```
pip install python-pptx
python relayout_figures.py "zyx lab.pptx" --slide 3 --top-reserve 72
```
(命令行版单位是英寸,`--top-reserve 1.0` 表示留 1 英寸;面板里单位是 pt,72pt = 1 英寸。)
