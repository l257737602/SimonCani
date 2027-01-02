# SimonCani

[项目路线](project-plan.html#route) · [任务与验收](PROJECT-PLAN.zh-CN.md#总流程) · [新对话交接](HANDOFF.zh-CN.md) · [自学检索目录](study-index.html)

SimonCani 从翻译 Luciano Canepari 的 *Natural Phonetics & Tonetics*（NPT）和制作 canIPA 字体起步，目标是让同一条发音记录既能准确记下来，也能唱出来。译本和字体各自交付，并为记音生成器、VoxFigura 扩展和歌唱合成器提供可以回查的依据。

| 项目路线 | 已有成果 | 沿着这条线继续 |
| --- | --- | --- |
| F · 字体与输入 | [F00a 试排 65 个符号](NPT-proof/SimonCani-proof.docx)，逐页核对印形，补齐[试验字体和 WPS 输入](npt/README.md#字体与输入) | [F01](project-plan.html#t-F01) 检查连结弧、附标和复制 |
| B、E · 译本与成书 | [B00a 三卷英文稿](project-plan.html#t-B00a)、[E02a 英文原页与可编辑图版](npt/work/english/NPT-English.html)、[E03 全书可编辑中文图稿](npt/work/chinese/NPT-Chinese-Figures.html)、[第一辑](npt/work/NPT-ZH.html)、3,252 组初译和[两种阅读版](project-plan.html#t-E00b) | [B03](project-plan.html#t-B03) 已完成，精校接 [B04](project-plan.html#t-B04)。按[批次](npt/work/chinese/batches.tsv)随章校图，[E04](project-plan.html#t-E04) 分卷验收 |
| D、G、X、V · 音值与记音 | [D00 格位索引](project-plan.html#t-D00)和[G00 重构方案](project-plan.html#t-G00) | [D01](project-plan.html#t-D01) 从四个元音建卡，再做 canIPA 生成、offIPA 转换和 VoxFigura 扩展 |
| S、P · 歌唱合成 | [S00 三个声音实验](voice/first-sound.html)与[两版交付目标](project-plan.html#t-P02) | [S01](project-plan.html#t-S01) 观察滑块，逐步验证元音、过渡与短句，分别验收 Standalone 和 VST3 |

每轮接手与收尾见 [AGENTS.md](AGENTS.md)。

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
