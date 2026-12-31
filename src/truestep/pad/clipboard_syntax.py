"""Lexical patterns shared by PAD clipboard readers."""

import re

_UI_ELEMENT_RE = re.compile(r"appmask(?:\['(?:\\.|[^'\\])*'\])+")
_IMAGE_REPOSITORY_LIST_RE = re.compile(
    r"\[\s*imgrepo(?:\['(?:\\.|[^'\\])*'\])+(?:\s*,\s*imgrepo(?:\['(?:\\.|[^'\\])*'\])+)*\s*\]"
)

# `$'''...'''` を先に試す。`Display.ShowCustomDialog` の CardTemplateJson は `$` なしの
# `'''...'''`(bare)で書かれる。閉じが無い開きは当てはめない(関係ない本文を飲み込まない)。
# PAD は本文の `'`・`"`・`\` を `\` でエスケープするので `\'` は閉じに数えない(`$'''\''''` は `'` 1 文字)。
# shortcut: `$fx'...'` (Power Fx, `\'` escaped, may span lines) has no other end mark, so an
# unclosed one (or one inside a plain `'...'` string) runs to the next `'`; none in the corpus,
# upgrade when Power Fx gets a real lexer.
_CLIPBOARD_TOKEN_RE = re.compile(
    r"\$fx'(?P<fx>(?:\\.|[^'\\])*)'|\$'''(?P<string>(?:\\.|[^\\])*?)'''|'''(?P<bare>(?:\\.|[^\\])*?)'''|/#(?P<comment>(?:\\#/|\\\\|(?!#/).)*)#/"
    rf"|(?P<image_list>{_IMAGE_REPOSITORY_LIST_RE.pattern})|(?P<ui_element>{_UI_ELEMENT_RE.pattern})",
    re.DOTALL,
)
