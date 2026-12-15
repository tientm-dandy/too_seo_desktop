from features.gemini_grok_checker.page import GeminiGrokCheckerPage

class GeminiCheckerPage(GeminiGrokCheckerPage):
    def __init__(self, parent=None):
        super().__init__(parent, provider="gemini")
