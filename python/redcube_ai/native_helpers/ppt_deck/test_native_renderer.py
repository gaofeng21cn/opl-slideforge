import os
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from PIL import Image

from redcube_ai.native_helpers import renderer_dependencies
from redcube_ai.native_helpers.ppt_deck import native, native_render_proof
from redcube_ai.native_helpers.ppt_deck import native_layout_grammar, native_manifest_qa
from redcube_ai.native_helpers.ppt_deck.native_layouts import common


class NativePptLibreOfficeRendererTest(unittest.TestCase):
    def test_safe_input_helpers_have_one_rca_owner_with_compatibility_exports(self):
        self.assertIs(native_manifest_qa.safe_text, common.safe_text)
        self.assertIs(native_manifest_qa.safe_list, common.safe_list)
        self.assertIs(native_layout_grammar.safe_text, common.safe_text)
        self.assertIs(native_layout_grammar.safe_list, common.safe_list)
        self.assertEqual(common.safe_text('  title  '), 'title')
        self.assertEqual(common.safe_text(None, 'fallback'), 'fallback')
        self.assertEqual(common.safe_list(['slide']), ['slide'])
        self.assertEqual(common.safe_list('slide'), [])

    def test_auto_renderer_binds_preprovisioned_true_render_capability(self):
        def fake_which(name):
            return {
                'soffice': '/usr/local/bin/soffice',
                'pdftoppm': '/usr/local/bin/pdftoppm',
            }.get(name)

        def fake_run(command, text, capture_output, check):
            if command[:2] == ['/usr/local/bin/soffice', '--version']:
                return native_render_proof.subprocess.CompletedProcess(command, 0, stdout='LibreOffice 26.2.3\n', stderr='')
            if command[:2] == ['/usr/local/bin/pdftoppm', '-v']:
                return native_render_proof.subprocess.CompletedProcess(command, 0, stdout='', stderr='pdftoppm version 26.04.0\n')
            raise AssertionError(f'unexpected command: {command}')

        with (
            mock.patch.object(renderer_dependencies.shutil, 'which', side_effect=fake_which),
            mock.patch.object(renderer_dependencies.Path, 'exists', return_value=False),
            mock.patch.object(native_render_proof.subprocess, 'run', side_effect=fake_run) as run,
        ):
            renderer = native.resolve_renderer('auto')

        self.assertEqual(renderer['kind'], 'libreoffice_headless')
        self.assertEqual(renderer['pipeline'], 'libreoffice_headless_pdf_png_v1')
        self.assertEqual(renderer['selection_policy'], 'helper_local_capability_probe_then_renderer_bind')
        self.assertEqual(renderer['dependency_provisioning_owner'], 'opl_connect_or_operator')
        self.assertEqual(len(run.call_args_list), 2)
        self.assertNotIn('bootstrap_policy', renderer)
        self.assertNotIn('dependency_install_commands', renderer)

    def test_auto_renderer_fails_closed_without_installing_dependencies(self):
        with (
            mock.patch.object(renderer_dependencies.shutil, 'which', return_value=None),
            mock.patch.object(renderer_dependencies.Path, 'exists', return_value=False),
            mock.patch.object(native_render_proof.subprocess, 'run') as run,
            mock.patch('sys.stderr') as stderr,
            self.assertRaises(SystemExit),
        ):
            native.resolve_renderer('auto')
        message = ''.join(call.args[0] for call in stderr.write.call_args_list if call.args)
        self.assertIn('missing_renderer_dependency', message)
        self.assertIn('local_native_ppt_renderer_capability_probe', message)
        self.assertIn('opl_connect_or_operator', message)
        self.assertIn('libreoffice_headless_pdf_png_v1', message)
        run.assert_not_called()

    def test_libreoffice_renderer_fails_closed_when_poppler_is_missing(self):
        def fake_which(name):
            return '/usr/local/bin/soffice' if name == 'soffice' else None

        with (
            mock.patch.object(renderer_dependencies.shutil, 'which', side_effect=fake_which),
            mock.patch.object(renderer_dependencies.Path, 'exists', return_value=False),
            self.assertRaises(SystemExit),
            mock.patch('sys.stderr') as stderr,
        ):
            native.resolve_renderer('libreoffice_headless')
        message = ''.join(call.args[0] for call in stderr.write.call_args_list if call.args)
        self.assertIn('pdftoppm', message)
        self.assertIn('Poppler', message)
        self.assertIn('local native PPT renderer probe/provisioning', message)

    def test_renderer_resolves_macos_homebrew_cask_libreoffice_app_path(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            cask_soffice = root / 'LibreOffice.app' / 'Contents' / 'MacOS' / 'soffice'
            cask_soffice.parent.mkdir(parents=True)
            cask_soffice.write_text('#!/bin/sh\n', encoding='utf-8')

            def fake_which(name):
                return '/usr/local/bin/pdftoppm' if name == 'pdftoppm' else None

            def fake_run(command, text, capture_output, check):
                if command[:2] == [str(cask_soffice), '--version']:
                    return native_render_proof.subprocess.CompletedProcess(command, 0, stdout='LibreOffice 26.2.3\n', stderr='')
                if command[:2] == ['/usr/local/bin/pdftoppm', '-v']:
                    return native_render_proof.subprocess.CompletedProcess(command, 0, stdout='', stderr='pdftoppm version 26.04.0\n')
                raise AssertionError(f'unexpected command: {command}')

            with (
                mock.patch.object(renderer_dependencies, 'MACOS_LIBREOFFICE_PATHS', (cask_soffice,)),
                mock.patch.object(renderer_dependencies.shutil, 'which', side_effect=fake_which),
                mock.patch.object(native_render_proof.subprocess, 'run', side_effect=fake_run),
            ):
                renderer = native.resolve_renderer('auto')

            self.assertEqual(renderer['soffice'], str(cask_soffice))
            self.assertEqual(renderer['pdftoppm'], '/usr/local/bin/pdftoppm')
            self.assertIn('LibreOffice 26.2.3', renderer['libreoffice_version'])
            self.assertEqual(renderer['dependency_provisioning_owner'], 'opl_connect_or_operator')
            self.assertNotIn('dependency_install_commands', renderer)

    def test_libreoffice_render_proof_records_hashes_versions_and_pipeline(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            pptx = root / 'deck.pptx'
            pptx.write_bytes(b'pptx')
            preview_dir = root / 'previews'
            output_pdf = root / 'proof.pdf'

            def fake_which(name):
                return {
                    'soffice': '/usr/local/bin/soffice',
                    'pdftoppm': '/usr/local/bin/pdftoppm',
                }.get(name)

            def fake_run(command, text, capture_output, check, timeout=None, **kwargs):
                if command[:2] == ['/usr/local/bin/soffice', '--version']:
                    return native_render_proof.subprocess.CompletedProcess(command, 0, stdout='LibreOffice 24.2.0\n', stderr='')
                if command[:2] == ['/usr/local/bin/pdftoppm', '-v']:
                    return native_render_proof.subprocess.CompletedProcess(command, 0, stdout='', stderr='pdftoppm version 24.02.0\n')
                if command[0] == '/usr/local/bin/soffice':
                    (output_pdf.parent / 'deck.pdf').write_bytes(b'pdf')
                    return native_render_proof.subprocess.CompletedProcess(command, 0, stdout='', stderr='')
                if command[0] == '/usr/local/bin/pdftoppm':
                    preview_dir.mkdir(parents=True, exist_ok=True)
                    Image.new('RGB', (32, 18), (255, 255, 255)).save(preview_dir / 'slide-1.png')
                    return native_render_proof.subprocess.CompletedProcess(command, 0, stdout='', stderr='')
                raise AssertionError(f'unexpected command: {command}')

            with (
                mock.patch.object(renderer_dependencies.shutil, 'which', side_effect=fake_which),
                mock.patch.object(native_render_proof.subprocess, 'run', side_effect=fake_run),
            ):
                proof = native.render_pptx(
                    pptx,
                    preview_dir,
                    output_pdf,
                    renderer_name='auto',
                )

            self.assertEqual(proof['renderer_kind'], 'libreoffice_headless')
            self.assertEqual(proof['renderer_pipeline'], 'libreoffice_headless_pdf_png_v1')
            self.assertEqual(proof['slide_count'], 1)
            self.assertEqual(proof['source_pptx_sha256'], native.file_sha256(pptx))
            self.assertEqual(proof['pdf_sha256'], native.file_sha256(output_pdf))
            self.assertEqual(len(proof['preview_png_hashes']), 1)
            self.assertIn('LibreOffice 24.2.0', proof['libreoffice_version'])
            self.assertIn('pdftoppm version 24.02.0', proof['poppler_version'])

            slides = native.attach_rendered_previews(
                [{'slide_id': 'S01', 'native_shapes': []}],
                proof,
            )
            self.assertEqual(slides[0]['renderer_kind'], 'libreoffice_headless')
            self.assertEqual(slides[0]['renderer_pipeline'], 'libreoffice_headless_pdf_png_v1')
            self.assertEqual(slides[0]['render_provenance']['preview_screenshot_sha256'], proof['preview_png_hashes'][0]['sha256'])
            self.assertEqual(slides[0]['preview_screenshot_dimensions'], {'width': 32, 'height': 18})
            self.assertEqual(slides[0]['render_provenance']['preview_screenshot_dimensions'], {'width': 32, 'height': 18})
            self.assertFalse(slides[0]['synthetic_preview'])

    def test_profile_reuse_and_in_process_pdf_rasterizers(self):
        import sys
        import types

        native_render_proof._cleanup_libreoffice_profile_dir()
        commands = []
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            pptx = root / 'deck.pptx'
            pptx.write_bytes(b'pptx')
            pdf_a = root / 'a' / 'proof.pdf'
            pdf_b = root / 'b' / 'proof.pdf'
            renderer = {'soffice': '/usr/local/bin/soffice', 'pdftoppm': '/usr/local/bin/pdftoppm'}

            def fake_run(command, text, capture_output, check, timeout=None, **kwargs):
                commands.append(command)
                out_dir = Path(command[command.index('--outdir') + 1])
                (out_dir / 'deck.pdf').write_bytes(b'%PDF-1.4')
                return native_render_proof.subprocess.CompletedProcess(command, 0, stdout='', stderr='')

            try:
                with mock.patch.object(native_render_proof.subprocess, 'run', side_effect=fake_run):
                    native_render_proof.render_pptx_to_pdf(pptx, pdf_a, renderer)
                    native_render_proof.render_pptx_to_pdf(pptx, pdf_b, renderer)
                profiles = [[arg for arg in cmd if arg.startswith('-env:UserInstallation=')][0] for cmd in commands]
                self.assertEqual(profiles[0], profiles[1])
                self.assertIn('--norestore', commands[0])
                profile_path = native_render_proof._LO_PROFILE_DIR
                self.assertIsNotNone(profile_path)
                self.assertTrue(profile_path.is_dir())

                class FakeImage:
                    def save(self, path, format='PNG'):
                        path.write_bytes(b'pdfium-png')
                    def close(self):
                        pass

                class FakeBitmap:
                    def to_pil(self):
                        return FakeImage()
                    def close(self):
                        pass

                class FakePage:
                    def render(self, scale):
                        return FakeBitmap()
                    def close(self):
                        pass

                class FakeDoc:
                    def __init__(self, _path):
                        pass
                    def __len__(self):
                        return 2
                    def __getitem__(self, _idx):
                        return FakePage()
                    def close(self):
                        pass

                fake_pdfium = types.SimpleNamespace(PdfDocument=FakeDoc)
                with (
                    mock.patch.dict(sys.modules, {'pypdfium2': fake_pdfium, 'fitz': None}),
                    mock.patch.object(native_render_proof.subprocess, 'run') as run_pdfium,
                ):
                    pages = native_render_proof.render_png_from_pdf(pdf_a, root / 'preview-pdfium', renderer)
                run_pdfium.assert_not_called()
                self.assertEqual([p.name for p in pages], ['slide-1.png', 'slide-2.png'])

                class FakePix:
                    def save(self, path):
                        Path(path).write_bytes(b'fitz-png')

                class FakeFitzPage:
                    def get_pixmap(self, matrix):
                        return FakePix()

                class FakeFitzDoc:
                    def __len__(self):
                        return 1
                    def __iter__(self):
                        return iter([FakeFitzPage()])
                    def close(self):
                        pass

                fake_fitz = types.SimpleNamespace(Matrix=lambda x, y: (x, y), open=lambda _p: FakeFitzDoc())
                with (
                    mock.patch.dict(sys.modules, {'pypdfium2': None, 'fitz': fake_fitz}),
                    mock.patch.object(native_render_proof.subprocess, 'run') as run_fitz,
                ):
                    pages = native_render_proof.render_png_from_pdf(pdf_a, root / 'preview-fitz', renderer)
                run_fitz.assert_not_called()
                self.assertEqual([p.name for p in pages], ['slide-1.png'])
                self.assertEqual(pages[0].read_bytes(), b'fitz-png')

                native_render_proof._cleanup_libreoffice_profile_dir()
                self.assertFalse(profile_path.exists())
            finally:
                native_render_proof._cleanup_libreoffice_profile_dir()

    def test_libreoffice_profile_keys_by_fontconfig_and_rebuilds_on_timeout(self):
        native_render_proof._cleanup_libreoffice_profile_dir()
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            pptx = root / 'deck.pptx'
            pptx.write_bytes(b'pptx')
            fc_a = root / 'fc-a.conf'
            fc_b = root / 'fc-b.conf'
            fc_a.write_text('<fontconfig/>', encoding='utf-8')
            fc_b.write_text('<fontconfig/>', encoding='utf-8')
            renderer = {'soffice': '/usr/local/bin/soffice', 'pdftoppm': '/usr/local/bin/pdftoppm'}

            try:
                with mock.patch.dict(os.environ, {'FONTCONFIG_FILE': str(fc_a)}, clear=False):
                    prof_a1 = native_render_proof._get_libreoffice_profile_dir()
                    self.assertEqual(native_render_proof._LO_PROFILE_DIR, prof_a1)
                    prof_a2 = native_render_proof._get_libreoffice_profile_dir()
                    self.assertEqual(prof_a1, prof_a2)
                with mock.patch.dict(os.environ, {'FONTCONFIG_FILE': str(fc_b)}, clear=False):
                    prof_b = native_render_proof._get_libreoffice_profile_dir()
                    self.assertNotEqual(prof_a1, prof_b)
                    self.assertEqual(native_render_proof._LO_PROFILE_DIR, prof_b)

                self.assertTrue(prof_a1.is_dir())
                self.assertTrue(prof_b.is_dir())
                native_render_proof._cleanup_libreoffice_profile_dir()
                self.assertFalse(prof_a1.exists())
                self.assertFalse(prof_b.exists())
                self.assertIsNone(native_render_proof._LO_PROFILE_DIR)

                seen_profiles: list[Path] = []
                seen_timeouts: list[float | None] = []
                attempt = {'count': 0}

                def timeout_then_succeed(command, text, capture_output, check, timeout=None, **kwargs):
                    seen_timeouts.append(timeout)
                    seen_profiles.append(native_render_proof._LO_PROFILE_DIR)
                    attempt['count'] += 1
                    if attempt['count'] == 1:
                        raise native_render_proof.subprocess.TimeoutExpired(command, timeout or 1.0)
                    out_dir = Path(command[command.index('--outdir') + 1])
                    (out_dir / 'deck.pdf').write_bytes(b'%PDF-1.4')
                    return native_render_proof.subprocess.CompletedProcess(command, 0, stdout='', stderr='')

                with (
                    mock.patch.dict(
                        os.environ,
                        {'FONTCONFIG_FILE': str(fc_a), 'OPL_LIBREOFFICE_TIMEOUT_SEC': '15'},
                        clear=False,
                    ),
                    mock.patch.object(native_render_proof.subprocess, 'run', side_effect=timeout_then_succeed),
                ):
                    with mock.patch('sys.stderr') as stderr, self.assertRaises(SystemExit):
                        native_render_proof.render_pptx_to_pdf(pptx, root / 'out1' / 'proof.pdf', renderer)
                    err_msg = ''.join(call.args[0] for call in stderr.write.call_args_list if call.args)
                    self.assertIn('timed out after 15s', err_msg)
                    timed_out_profile = seen_profiles[0]
                    self.assertIsNotNone(timed_out_profile)
                    self.assertFalse(timed_out_profile.exists())

                    native_render_proof.render_pptx_to_pdf(pptx, root / 'out2' / 'proof.pdf', renderer)
                    rebuilt_profile = seen_profiles[1]
                    self.assertIsNotNone(rebuilt_profile)
                    self.assertNotEqual(timed_out_profile, rebuilt_profile)
                    self.assertTrue(rebuilt_profile.is_dir())
                    self.assertEqual(seen_timeouts, [15.0, 15.0])
            finally:
                native_render_proof._cleanup_libreoffice_profile_dir()


if __name__ == '__main__':
    unittest.main()
