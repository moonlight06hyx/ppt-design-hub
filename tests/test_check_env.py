from pathlib import Path
import sys

sys.path.insert(0, str(Path(__file__).parents[1] / "src"))

from ppt_design_hub.check_env import SKILL_NAMES, _find_skill


def test_check_env_finds_companion_skills_in_nested_layout(tmp_path):
    skill = tmp_path / "skills" / "diagram-design"
    (skill / "scripts").mkdir(parents=True)
    (skill / "SKILL.md").write_text("name: diagram-design\n", encoding="utf-8")
    (skill / "scripts" / "export_svg.py").write_text("pass\n", encoding="utf-8")

    found = _find_skill("diagram-design", [tmp_path])
    assert found == skill
    assert len(SKILL_NAMES) == 6
