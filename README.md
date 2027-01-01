# SimonCani

[新对话从这里接手](HANDOFF.zh-CN.md) · [项目沿革](PROJECT-PLAN.zh-CN.md#项目沿革) · [项目总路线](PROJECT-PLAN.zh-CN.md) · [离线进度板](project-plan.html) · [自学检索目录](study-index.html)

本工作区包含 NPT 译本、SimonCani 字体、音值库、canIPA 记音与 offIPA 转换、VoxFigura 扩展和人声合成器。每轮接手与收尾见 [AGENTS.md](AGENTS.md)。

项目最初要解决的是把 NPT 里的音标准确放进 Word。从[最早的 65 个符号](NPT-proof/SimonCani-NPT-map.json)起步，逐步做出独立的 [SimonCani NPT 字体](npt/README.md#字体与转写沿革)、三卷可编辑英文稿和 3,252 组英中对照。这些材料现在也用来设计 canIPA 记音工具和歌唱合成器。打开[进度板上的项目沿革](project-plan.html#history)，可以按顺序查看校样、转写稿、译稿与早期声音实验。

[![CC BY-SA 4.0](https://img.shields.io/badge/License-CC%20BY--SA%204.0-lightgrey.svg)](http://creativecommons.org/licenses/by-sa/4.0/)

This repo hosts _SimonCani_, a font designed to write phonetics using Luciano Canepari's canIPA (http://www.canipa.net/doku.php). It's a spiritual successor to [_Sophonetica_](https://github.com/giancarloantonucci/Sophonetica/tree/main), another older font.

_SimonCani_ is licensed under the [Creative Commons Attribution-ShareAlike 4.0 International License][license].

## Usage on the web

This repo also allows you to easily embed _SimonCani_ into your web content through a CDN. To use it, add the following code to the header of your HTML document:

```html
<link rel="stylesheet" href="https://cdn.jsdelivr.net/gh/giancarloantonucci/SimonCani/font.css">
<style>
  canipa {
    font-family: SimonCani, serif;
  }
</style>
```
