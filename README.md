# WeBook Vocab Builder

从微信读书划线生成单词表 Word 文档——带音标、中文翻译、词频和双语例句。

## 工作原理

1. 从微信读书 API 拉取你在一本书里的所有划线
2. 提取单词（过滤掉短语、标点、数字）
3. 自动补充 IPA 音标、中文翻译、词频排名、双语例句
4. 按词频从高到低排列，输出排好版的 Word 文档

## 前置条件

- Python 3.x
- 微信读书 API Key（格式 `wrk-xxxxxxxx`）

```bash
pip install python-docx eng-to-ipa
```

## 使用方法

```bash
export WEREAD_API_KEY=wrk-xxxxxxxx
python scripts/generate.py "CB_3uL7ZR7Xt9HN6sj6sw7Ip6iK" "Engineering in Plain Sight"
```

在 Claude Code / WorkBuddy 中直接说「导出 XX 书的单词本」即可。

## 输出格式

6 列 Word 表格，微软雅黑字体：

| # | Word | 音标 | 中文 | 词频 | 例句 / Example |

- 例句行：英文（斜体）+ 中文翻译（灰色）
- 交替行底色（蓝白相间）
- 紧凑排版，适合打印学习

## 本地缓存

- `assets/translations.json` — 中文翻译词典（3300+ 词条）
- `assets/example_sentences.json` — 双语例句库（1300+ 词条）
- `assets/freq_50k.txt` — 5 万英语词频表
- `assets/lemma_cache.json` — 词形还原映射

## 处理缺失内容

首次对一本新书运行时，部分单词可能缺翻译或例句。脚本会导出 `<书名>_missing.json`，列出所有缺失项。交给 Claude/WorkBuddy 批量补充后重新运行即可。

## 项目结构

```
webook-vocab-builder/
  SKILL.md              # Claude Code 技能定义
  scripts/
    generate.py         # 主脚本
  assets/
    translations.json   # 中文翻译缓存
    example_sentences.json  # 例句缓存
    freq_50k.txt        # 词频数据
    lemma_cache.json    # 词形还原
  references/           # 参考文档
```

## License

MIT
