import shutil
import subprocess
import zipfile
from pathlib import Path

import pytest
from pptx import Presentation

SCRIPTS = Path(__file__).parent.parent / "shared/scripts"
CODE = """
const pptxgen = require('pptxgenjs'); const pptx = new pptxgen();
(function () { const slide = pptx.addSlide(); slide.background = { color: 'FFFFFF' };
  slide.addText('Hello', { x: 1, y: 1, w: 5, h: 1, valign: 'top' });
  slide.addChart(pptx.charts.BAR, [{ name: 's', labels: ['a', 'b'], values: [1, 2] }], { x: 1, y: 2, w: 5, h: 3 }); })();
pptx.writeFile({ fileName: 'output.pptx' });
"""


@pytest.mark.skipif(
    not shutil.which("node") or not (SCRIPTS / "node_modules/pptxgenjs").exists(), reason="run setup_deps first"
)
def test_output_has_no_folder_entries_and_keeps_its_content(tmp_path):
    (tmp_path / "images").mkdir()
    (tmp_path / "code.js").write_text(CODE)
    output = tmp_path / "output.pptx"
    subprocess.run(
        ["node", SCRIPTS / "run_pptxgenjs.js", tmp_path / "code.js", tmp_path / "images", output], check=True, capture_output=True
    )
    with zipfile.ZipFile(output) as z:
        assert z.testzip() is None
        assert not [name for name in z.namelist() if name.endswith("/")]
    shapes = Presentation(output).slides[0].shapes
    assert shapes[0].text_frame.text == "Hello"
    assert list(shapes[1].chart.plots[0].series[0].values) == [1, 2]
