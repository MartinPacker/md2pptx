from __future__ import annotations

"""
pptx_code
"""

version = "0.0"

import globals

class PptxCode:
    def __init__(self):
        pass

    def run(self, prs, slide, renderingRectangle, codeLines, codeType):
        # Turn code lines into a string as that is what Pygments requires
        code = '\n'.join(codeLines)
        

        from pygments import highlight
        from pygments.lexers import PythonLexer
        from pygments.formatters import HtmlFormatter

        # Create a formatter and set parameters to control it
        formatter = HtmlFormatter()
        formatter.noclasses = True
        formatter.nowrap = True
        
        
        # Do the syntax highlighting and split into array on newlines
        augmentedLines = highlight(code, PythonLexer(), formatter)
        
        return augmentedLines.split("\n")
