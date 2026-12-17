"""Tests for the motion layer (motion.py + motion.css). No network: the Gemini client is stubbed.

Run from the repo root:  python -m pytest tests/  (or python -m unittest discover -s tests -v)
"""
import os
import re
import sys
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
import motion  # noqa: E402

CSS = open(os.path.join(ROOT, "motion.css"), encoding="utf-8").read()
MOTOR = "🚗 Motor QCR Generator"
HEALTH = "🏥 Health Insurance (GMC)"


class MotionCss(unittest.TestCase):
    def test_no_less_than_sign(self):
        # Streamlit's HTML sanitiser drops a <style> block whose text contains "<".
        self.assertNotIn("<", CSS)

    def test_style_block_is_one_tagged_style_element(self):
        block = motion.motion_style_block()
        self.assertTrue(block.startswith('<style id="cu-motion">'))
        self.assertTrue(block.rstrip().endswith("</style>"))
        self.assertEqual(block.count("<style"), 1)

    def test_reduced_motion_branch_covers_every_animated_hook(self):
        reduced = CSS.split("@media (prefers-reduced-motion: reduce)", 1)[1]
        for hook in ('[data-testid="stMainBlockContainer"]', '[class*="st-key-cu_route_"]',
                     '[data-testid="stExpanderDetails"]', '[data-testid="stSelectboxVirtualDropdown"]'):
            self.assertIn(hook, reduced, hook)

    def test_no_hashed_emotion_classes(self):
        rules = re.sub(r"/\*.*?\*/", "", CSS, flags=re.S)
        self.assertIsNone(re.search(r"st-emotion-cache|\.e[0-9a-z]{6,}\b", rules))

    def test_only_compositor_friendly_properties_are_animated(self):
        for frames in re.findall(r"@keyframes[^{]+\{(.*?)\n\}", CSS, flags=re.S):
            props = set(re.findall(r"([a-z-]+)\s*:", frames))
            self.assertTrue(props <= {"opacity", "translate", "transform", "clip-path"}, props)


_APP = f"""
import sys, runpy
sys.path.insert(0, {ROOT!r})
from google import genai
class _NoClient:
    def __init__(self, *a, **k):
        raise RuntimeError("Gemini disabled in tests")
genai.Client = _NoClient
runpy.run_path({os.path.join(ROOT, "app.py")!r}, run_name="__main__")
"""


class AppSmoke(unittest.TestCase):
    def _run(self):
        from streamlit.testing.v1 import AppTest
        return AppTest.from_string(_APP, default_timeout=60).run()

    @staticmethod
    def _motion_blocks(at):
        return [m for m in at.markdown if 'id="cu-motion"' in str(m.value)]

    def test_renders_with_one_motion_block_across_reruns(self):
        at = self._run()
        self.assertFalse(at.exception)
        self.assertEqual(len(self._motion_blocks(at)), 1)
        at.run()
        self.assertFalse(at.exception)
        self.assertEqual(len(self._motion_blocks(at)), 1)

    def test_both_modules_render_when_the_domain_changes(self):
        at = self._run()
        self.assertEqual(at.sidebar.selectbox[0].value, MOTOR)
        heads = lambda: [h.value for h in at.subheader]
        self.assertIn("🚗 Motor Insurance QCR Generation Module", heads())
        at.sidebar.selectbox[0].set_value(HEALTH).run()
        self.assertFalse(at.exception)
        self.assertEqual(len(self._motion_blocks(at)), 1)
        self.assertIn("🏥 Health Insurance (GMC) Analyzer", heads())
        self.assertNotIn("🚗 Motor Insurance QCR Generation Module", heads())


if __name__ == "__main__":
    unittest.main()
