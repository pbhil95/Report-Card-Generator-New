"""
report_generator.py  -  Jinja2 HTML rendering for individual and combined reports.

Responsibilities:
  * Load templates from TEMPLATES_DIR
  * Render individual student reports
  * Render combined all-students report
  * Render dashboard
  * Copy logo / watermark assets
"""

from __future__ import annotations
import logging
import shutil
import sys
from datetime import datetime
from pathlib import Path

from jinja2 import Environment, FileSystemLoader

log = logging.getLogger('reportcard.XI')


class ReportGenerator:
    def __init__(self, templates_dir: Path, output_dir: Path, assets_dir: Path):
        self.output_dir   = output_dir
        self.assets_dir   = assets_dir
        output_dir.mkdir(parents=True, exist_ok=True)

        shared_templates = _find_shared_templates_dir(templates_dir)
        # Shared templates come FIRST so dashboard_template.html and _macros.html
        # resolve to the shared versions; format-specific templates fall through
        # to templates_dir as fallback.
        self._env = Environment(loader=FileSystemLoader(
            [str(shared_templates), str(templates_dir)]
        ))
        self._env.filters['replace']     = lambda s, old, new: str(s).replace(old, new)
        self._env.filters['proper_case'] = _proper_case_filter

        self._tmpl_individual   = self._env.get_template('student_template.html')
        self._tmpl_all          = self._env.get_template('all_students_template.html')
        self._tmpl_dashboard    = self._env.get_template('dashboard_template.html')

        # Compute relative fonts path from output -> templates/fonts
        fonts_dir = templates_dir / 'fonts'
        if fonts_dir.exists():
            import os
            self.fonts_path = os.path.relpath(fonts_dir, output_dir).replace('\\', '/') + '/'
        else:
            self.fonts_path = '../templates/fonts/'

    # -----------------------------------------------------------------
    #  Assets
    # -----------------------------------------------------------------

    def copy_asset(self, base_name: str) -> str:
        """Copy an image asset (logo / watermark) to output_dir. Returns filename or ''."""
        for ext in ['.png', '.jpg', '.jpeg', '.PNG', '.JPG']:
            src = self.assets_dir / f"{base_name}{ext}"
            if src.exists():
                dest = self.output_dir / src.name
                shutil.copy2(src, dest)
                log.info(f"📋 Copied asset: {src.name}")
                return src.name
        log.warning(f"⚠️  Asset '{base_name}' not found in {self.assets_dir}")
        return ''

    # -----------------------------------------------------------------
    #  Rendering
    # -----------------------------------------------------------------

    def _base_ctx(self, school_logo: str, watermark: str, school: dict) -> dict:
        return {
            'school_logo':      school_logo,
            'watermark_image':  watermark,
            'school':           school,
            'fonts_path':       self.fonts_path,
        }

    def render_individual(
        self,
        student: dict,
        school: dict,
        school_logo: str,
        watermark: str,
    ) -> None:
        """Write one student's HTML report to output_dir."""
        ctx = self._base_ctx(school_logo, watermark, school)
        ctx['student'] = student
        html = self._tmpl_individual.render(ctx)
        out_path = self.output_dir / student['report_filename']
        out_path.write_text(html, encoding='utf-8')

    def render_all_students(
        self,
        all_students: list[dict],
        school: dict,
        school_logo: str,
        watermark: str,
    ) -> None:
        """Write combined all-students HTML to output_dir/all_students_report.html."""
        ctx = self._base_ctx(school_logo, watermark, school)
        ctx['students'] = all_students
        html = self._tmpl_all.render(ctx)
        (self.output_dir / 'all_students_report.html').write_text(html, encoding='utf-8')

    def render_dashboard(
        self,
        all_students: list[dict],
        school: dict,
    ) -> None:
        """Write dashboard index.html to output_dir."""
        dashboard_students = [
            {
                'roll':           s['roll'],
                'name':           s['name'],
                'father':         s['father'],
                'marks':          s['marks'],
                'overall_display': s.get('overall_display', s['marks']),
                'percentage':     s['percentage'],
                'rank':           s['rank'],
                'result':         s['result'],
                'photo_path':     s['photo_path'],
                'report_filename':s['report_filename'],
                'class_section':  s['class_section'],
                'session':        s['session'],
            }
            for s in all_students
        ]
        pass_count = sum(1 for s in all_students if s['result'] == 'Pass')
        ctx = {
            'students':         dashboard_students,
            'school':           school,
            'total_students':   len(dashboard_students),
            'generation_date':  datetime.now().strftime('%d-%m-%Y'),
            'fonts_path':       self.fonts_path,
            'pass_count':       pass_count,
            'fail_count':       len(dashboard_students) - pass_count,
            'avg_percentage':   _class_average(all_students),
            'top_percentage':   _highest_score(all_students),
        }
        html = self._tmpl_dashboard.render(ctx)
        (self.output_dir / 'index.html').write_text(html, encoding='utf-8')


# -----------------------------------------------------------------
#  Private helpers
# -----------------------------------------------------------------

def _proper_case_filter(text) -> str:
    if not text:
        return ''
    return str(text).strip().title()


def _class_average(students: list[dict]) -> str:
    vals = []
    for s in students:
        try:
            vals.append(float(s['percentage']))
        except (ValueError, TypeError):
            pass
    if not vals:
        return 'N/A'
    return f"{sum(vals)/len(vals):.1f}"


def _highest_score(students: list[dict]) -> str:
    vals = []
    for s in students:
        try:
            vals.append(float(s['percentage']))
        except (ValueError, TypeError):
            pass
    if not vals:
        return 'N/A'
    return f"{max(vals):.1f}"


def _find_shared_templates_dir(templates_dir: Path) -> Path:
    """
    Resolve shared/templates for both source runs and frozen bundles.
    """
    candidates: list[Path] = []

    here = Path(__file__).resolve()
    candidates.extend([
        here.parents[2] / 'shared' / 'templates',  # <repo>/shared/templates
        templates_dir.parent / 'shared' / 'templates',
        templates_dir.parent.parent / 'shared' / 'templates',
        templates_dir.parent.parent.parent / 'shared' / 'templates',
    ])

    if getattr(sys, 'frozen', False):
        exe_dir = Path(sys.executable).resolve().parent
        candidates.extend([
            exe_dir / '_internal' / 'shared' / 'templates',
            exe_dir / 'shared' / 'templates',
        ])
        meipass = getattr(sys, '_MEIPASS', None)
        if meipass:
            candidates.append(Path(meipass) / 'shared' / 'templates')

    seen = set()
    for c in candidates:
        c = c.resolve()
        if c in seen:
            continue
        seen.add(c)
        if c.exists():
            return c

    # Fallback keeps existing behavior if shared templates are unavailable.
    return templates_dir
