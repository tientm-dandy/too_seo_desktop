import ast
from pathlib import Path
s=Path(__file__).resolve().parents[1]; p=s/'features/perplexity_checker'; p.mkdir(exist_ok=True)
(p/'__init__.py').write_text('',encoding='utf-8')
tree=ast.parse((s/'engine/gpt_checker_v33.py').read_text(encoding='utf-8'))
f=next(n for n in tree.body if isinstance(n,ast.FunctionDef) and n.name=='highlight_keywords_v26_text')
js=next(n.value.value for n in f.body if isinstance(n,ast.Assign) and any(isinstance(t,ast.Name) and t.id=='script' for t in n.targets))
a=js.index('    const target = canonical(prompt);'); b=js.index('    const ignoredExact')
js=js[:a]+'''    const visibleForScan = el => !!el && !el.closest('[hidden],[aria-hidden="true"]') && getComputedStyle(el).display !== 'none' && getComputedStyle(el).visibility !== 'hidden' && el.getBoundingClientRect().width > 0 && el.getBoundingClientRect().height > 0;
    const scanRoot = arguments[0];
    const answerRoot = scanRoot;
    const target = '';
    if (!scanRoot?.isConnected) throw new Error('ANSWER_ROOT_LOST');
'''+js[b:]
js=js.replace("const prompt = arguments[0] || '';", "const draw = arguments[2] === true;")
js=js.replace('const keyword = canonicalKeyword(originalKeyword);','const keyword = canonicalKeyword(originalKeyword).toLocaleLowerCase();')
js=js.replace('const start = flat.indexOf(keyword, from);','const start = flat.toLocaleLowerCase().indexOf(keyword, from);')
a=js.index('    let targetMatch = null;'); b=js.index('    return {',a)
js=js[:a]+'''    let visualTotal = 0;
    let firstKeyword = '';
    let firstVisible = false;
    if (draw) for (const m of [...selected].reverse()) {
        const range = makeRange(m);
        if (!range || range.collapsed) continue;
        const span = document.createElement('span');
        span.className = 'keyword-red-box per-keyword-box';
        span.style.cssText = 'outline:2px solid red;outline-offset:1px;box-decoration-break:clone';
        span.appendChild(range.extractContents());range.insertNode(span);
        visualTotal++;firstKeyword=m.keyword;firstVisible=true;
    }
'''+js[b:]
js=js.replace("if (parent.closest('.keyword-red-overlay,#keyword-check-badge')) continue;", "if (parent.closest('.keyword-red-overlay,#keyword-check-badge,sup,[data-testid*=citation],nav,aside')) continue;\n        if (/^(https?:\\/\\/|www\\.)\\S+$/i.test((node.nodeValue||'').trim())) continue;")
js=js.replace('    const canonicalKeyword = canonical;', r"""
    // Preserve DOM offsets while normalizing grapheme clusters (Vietnamese NFD and case).
    const oldFlat=flat,oldStart=[...mapStart],oldEnd=[...mapEnd];
    flat='';mapStart.length=0;mapEnd.length=0;
    for(const part of new Intl.Segmenter('vi',{granularity:'grapheme'}).segment(oldFlat)) {
        const normalized=part.segment.normalize('NFC').toLocaleLowerCase();
        for(let j=0;j<normalized.length;j++) {
            flat+=normalized[j];mapStart.push(oldStart[part.index]);
            mapEnd.push(oldEnd[part.index+part.segment.length-1]);
        }
    }
    const canonicalKeyword = canonical;
""")
(p/'gpt_matcher.py').write_text('"""GPT v26 DOM matcher adapted ONLY for explicit PER root, case folding and all marks.\nGenerated from the unchanged GPT source; retains NFC, text-node mapping and Unicode boundaries.\n"""\nMATCH_JS = '+repr(js)+'\n',encoding='utf-8')
