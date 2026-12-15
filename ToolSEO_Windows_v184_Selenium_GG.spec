# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller onedir packaging. v18.4.2 GPT-style UI; original 4 modules remain included."""
from PyInstaller.utils.hooks import collect_all, collect_submodules

selenium_datas, selenium_binaries, selenium_hidden = collect_all('selenium')
selenium_datas = [(src,dst) for src,dst in selenium_datas if not any(part in str(src).replace('\\','/').split('/') for part in ('macos','linux-x86_64','linux-arm64'))]
keyring_hidden = collect_submodules('keyring.backends')

a = Analysis(
    ['app.py'],
    pathex=['.'],
    binaries=selenium_binaries,
    datas=[
        ('assets', 'assets'),
        ('samples', 'samples'),
        ('chrome_mb_http_helper', 'chrome_mb_http_helper'),
        *selenium_datas,
    ],
    hiddenimports=[
        'engine.gpt_checker_v33',
        'features.perplexity_checker.page',
        'features.perplexity_checker.engine',
        'features.perplexity_checker.gemini_flow',
        'engine.source_links',
        'features.faq_docx_generator.page',
        'features.faq_docx_generator.engine',
        'features.faq_docx_generator.download_control',
        'features.slug_url_mapping.page',
        'features.slug_url_mapping.engine',
        'features.doc_pdf_converter.page',
        'features.doc_pdf_converter.engine',
        'pythoncom',
        'pywintypes',
        'win32com.client',
        'features.redirect_checker.page',
        'features.redirect_checker.engine',
        'features.redirect_checker.mb_http_runner',
        'features.redirect_checker.http_core',
        'features.redirect_checker.attached_chrome',
        'features.gemini_grok_checker.page',
        'features.gemini_checker.page',
        'features.gemini_grok_checker.engine',
        'features.gemini_grok_checker.profiles',
        'features.gemini_grok_checker.dom_scripts',
        'core.feature_registry',
        'core.process_runner',
        'core.settings_store',
        'core.app_paths',
        'core.desktop_shortcut',
        *selenium_hidden, *keyring_hidden,
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['features.grok_checker', 'features.keyword_checker'],
    noarchive=False,
)
pyz = PYZ(a.pure)
exe = EXE(pyz, a.scripts, [], exclude_binaries=True,
          name='Tool SEO v1846 Separate AI', console=False, icon='assets/cat_icon.ico',
          strip=False, upx=False)
coll = COLLECT(exe, a.binaries, a.datas, strip=False, upx=False,
               name='Tool SEO v1846 Separate AI')
