# -*- coding: utf-8 -*-
"""
Cloud Uploader - pyRevit Tool
Batch converts local Revit models to ACC cloud models.

v2 additions over v1:
  - Skip link loading via WorksetConfiguration (CloseAllWorksets)
  - Quiet mode (errors only in UI, full detail to disk log)
  - Batch config file (JSON) to pre-fill UI fields

Requires: Revit 2023+, user signed into ACC in Revit session.
IDs must be obtained from APS Data Management API beforehand.

Author: Sanjay Chauhan
Version: 2.0
"""
__title__ = "Cloud\nUploader"
__doc__ = "Batch upload RVT to ACC with checkpoint/resume, saved targets, and auto-workset optimization."
__version__ = "2.1"

import io
import os
import re
import json
import datetime
import traceback
import threading

try:
    from urlparse import urlparse, parse_qs
except ImportError:
    from urllib.parse import urlparse, parse_qs

try:
    from urllib import unquote
except ImportError:
    from urllib.parse import unquote

# --------------------------------------------------------------------------
# pyRevit imports
# --------------------------------------------------------------------------
from pyrevit import forms
from pyrevit.framework import Windows

# --------------------------------------------------------------------------
# .NET / Revit API imports
# --------------------------------------------------------------------------
import clr
clr.AddReference('RevitAPI')
clr.AddReference('RevitAPIUI')
clr.AddReference('System.Windows.Forms')  # for FolderBrowserDialog / OpenFileDialog

from System import Guid
from System.Windows.Forms import (
    OpenFileDialog, FolderBrowserDialog, DialogResult,
    Application as WinFormsApp,
)
from System.IO import Path, File, Directory

from Autodesk.Revit.DB import (
    BasicFileInfo,
    OpenOptions,
    DetachFromCentralOption,
    ModelPathUtils,
    WorksetConfiguration,
    WorksetConfigurationOption,
)
from Autodesk.Revit.Exceptions import (
    RevitServerUnauthenticatedUserException,
    RevitServerUnauthorizedException,
    RevitServerModelAlreadyExistsException,
    RevitServerCommunicationException,
    RevitServerModelNameBreaksConventionException,
)

# --------------------------------------------------------------------------
# pyRevit host access
# --------------------------------------------------------------------------
app   = __revit__.Application


# ==========================================================================
# DATA MODEL
# ==========================================================================

class ModelItem(object):
    """Represents one RVT file in the list. Bound to ListView rows."""

    STATUS_PENDING  = "Pending"
    STATUS_CLOUD    = "Already cloud"
    STATUS_MISSING  = "File not found"
    STATUS_DONE     = "Done"
    STATUS_ERROR    = "Error"
    STATUS_SKIPPED  = "Skipped"

    def __init__(self, full_path):
        self.full_path  = full_path
        self.file_name  = Path.GetFileName(full_path)
        self.short_path = self._shorten(full_path)
        self.status     = self.STATUS_PENDING
        self.is_checked = True
        self.is_enabled = True   # False for already-cloud or missing files
        self.revit_version = self._detect_version()
        self._check_file()

    def _detect_version(self):
        """Read Revit version from file header (fast, no document open)."""
        try:
            info = BasicFileInfo.Extract(self.full_path)
            match = re.search(r'20\d{2}', str(info.Format))
            return match.group() if match else "?"
        except Exception:
            return "?"

    def _shorten(self, path, max_len=35):
        """Abbreviate long paths for display."""
        if len(path) <= max_len:
            return path
        parts = path.split(os.sep)
        if len(parts) > 3:
            return os.sep.join(parts[:2]) + os.sep + '...' + os.sep + parts[-1]
        return path[-max_len:]

    def _check_file(self):
        """Pre-validate file existence. Cloud status checked on open."""
        if not File.Exists(self.full_path):
            self.status     = self.STATUS_MISSING
            self.is_checked = False
            self.is_enabled = False


# ==========================================================================
# GUID VALIDATION HELPERS
# ==========================================================================

def _try_parse_guid(text):
    """Return (Guid, None) on success or (None, error_message) on failure.
    IronPython 2.7: Guid.TryParse not available, use try/except."""
    text = text.strip()
    # Strip common APS prefixes users might accidentally paste
    for prefix in ('b.', 'a.'):
        if text.startswith(prefix):
            text = text[2:].strip()
    try:
        g = Guid(text)
        return g, None
    except Exception:
        return None, "Not a valid GUID: {}".format(text)


def _normalize_guid_text(text):
    """Normalize possible APS/ACC GUID values for comparison."""
    if not text:
        return ""
    text = text.strip()
    text_l = text.lower()
    if text_l.startswith("b.") or text_l.startswith("a."):
        text = text[2:]
    return text.lower()


def _validate_folder_urn(text):
    """Basic sanity check on folder URN format."""
    text = text.strip()
    if not text:
        return False, "Folder URN is required."
    if not (text.startswith('urn:adsk.wipprod:') or text.startswith('urn:adsk.wipstg:')):
        return False, "Folder URN should start with 'urn:adsk.wipprod:' or 'urn:adsk.wipstg:'"
    return True, None


# ==========================================================================
# MAIN WINDOW
# ==========================================================================

class CloudUploaderWindowV2(forms.WPFWindow):
    """
    Modal WPF dialog for batch SaveAsCloudModel workflow (v2).
    Adds skip-links (CloseAllWorksets), quiet mode, and batch config.
    """

    def __init__(self):
        forms.WPFWindow.__init__(self, 'ui.xaml')
        # IronPython 2.7 ignores Width/Height set in XAML -- set in Python.
        self.Width    = 600
        self.Height   = 800
        self.MinWidth = 500
        self.MinHeight = 650
        self._models = []          # list of ModelItem
        self._running = False
        self._quiet = False        # quiet mode: errors only in UI
        self._log_lines = []
        self._log_file_path = None
        self._log_file_handle = None
        self._watchdog_stop = threading.Event()
        self._watchdog_thread = None
        self._doevents_counter = 0
        # Checkpoint/resume state
        self._completed_files_dict = {}
        self._batch_started_at = None
        # Memory warning state
        self._memory_warning_issued = False
        self._max_files_before_warning = 15
        self._max_memory_gb = 8.0
        self._saved_targets = []
        self.Closing += self._on_window_closing
        self._populate_targets_combo()
        self._update_run_button()

    def _on_window_closing(self, sender, args):
        """Prevent close during batch; clean up resources otherwise."""
        if self._running:
            args.Cancel = True
            return
        self._stop_watchdog()
        self._close_log_handle()

    def _close_log_handle(self):
        """Close the persistent log file handle if open."""
        if self._log_file_handle:
            try:
                self._log_file_handle.close()
            except Exception:
                pass
            self._log_file_handle = None

    # ------------------------------------------------------------------
    # CHECKPOINT / RESUME
    # ------------------------------------------------------------------

    def _get_checkpoint_path(self):
        """Return path to the checkpoint JSON file."""
        temp_root = os.environ.get('TEMP') or os.environ.get('TMP') or os.getcwd()
        return os.path.join(temp_root, "CloudUploader", "cloud_uploader_v2_checkpoint.json")

    def _load_checkpoint(self):
        """Load checkpoint. Returns (data_dict, None) or (None, error_string)."""
        path = self._get_checkpoint_path()
        if not os.path.exists(path):
            return None, "No checkpoint file"
        try:
            with io.open(path, 'r', encoding='utf-8') as f:
                return json.loads(f.read()), None
        except (IOError, ValueError) as ex:
            return None, str(ex)

    def _checkpoint_matches_current(self, checkpoint, acct_id, proj_id, folder_urn, file_list):
        """Check if checkpoint matches current batch. Returns (bool, reason)."""
        if not checkpoint:
            return False, "No checkpoint"
        if _normalize_guid_text(checkpoint.get('account_id', '')) != _normalize_guid_text(acct_id):
            return False, "Account ID changed"
        if _normalize_guid_text(checkpoint.get('project_id', '')) != _normalize_guid_text(proj_id):
            return False, "Project ID changed"
        if checkpoint.get('folder_urn', '').strip() != folder_urn.strip():
            return False, "Folder URN changed"
        cp_files = set(
            os.path.normcase(os.path.abspath(f))
            for f in checkpoint.get('file_list', [])
        )
        cur_files = set(
            os.path.normcase(os.path.abspath(f))
            for f in file_list
        )
        if cp_files != cur_files:
            return False, "File list changed"
        return True, None

    def _save_checkpoint(self, acct_id, proj_id, folder_urn, file_list,
                         completed_dict, batch_settings):
        """Write checkpoint JSON to disk after each processed file."""
        path = self._get_checkpoint_path()
        try:
            dir_path = os.path.dirname(path)
            if not os.path.isdir(dir_path):
                os.makedirs(dir_path)
            data = {
                'version': '2.1',
                'created_at': self._batch_started_at or self._timestamp(),
                'last_updated': self._timestamp(),
                'account_id': acct_id,
                'project_id': proj_id,
                'folder_urn': folder_urn,
                'batch_settings': batch_settings,
                'file_list': file_list,
                'completed_files': completed_dict
            }
            with io.open(path, 'w', encoding='utf-8') as f:
                f.write(json.dumps(data, indent=2, ensure_ascii=False))
        except Exception as ex:
            self._log("WARNING: checkpoint save failed: {}".format(str(ex)), level="error")

    def _filter_resumed_models(self, models, checkpoint):
        """Return only unprocessed models. Mark completed ones in UI."""
        completed_paths = set(
            os.path.normcase(os.path.abspath(p))
            for p in checkpoint.get('completed_files', {}).keys()
        )
        remaining = []
        for m in models:
            norm = os.path.normcase(os.path.abspath(m.full_path))
            if norm in completed_paths:
                info = checkpoint['completed_files'].get(m.full_path, {})
                r = info.get('result', 'done')
                if r == 'done':
                    m.status = ModelItem.STATUS_DONE
                elif r == 'skipped':
                    m.status = ModelItem.STATUS_SKIPPED
                else:
                    m.status = ModelItem.STATUS_ERROR
            else:
                remaining.append(m)
        return remaining

    # ------------------------------------------------------------------
    # MEMORY MONITORING
    # ------------------------------------------------------------------

    def _get_revit_memory_gb(self):
        """Get Revit process memory in GB via .NET."""
        try:
            from System.Diagnostics import Process as SysProcess
            proc = SysProcess.GetCurrentProcess()
            return float(proc.WorkingSet64) / (1024.0 * 1024.0 * 1024.0)
        except Exception:
            return None

    def _check_memory_warning(self, files_processed):
        """Check thresholds, return (should_warn, message). Fires once per batch."""
        if self._memory_warning_issued:
            return False, None

        mem_gb = self._get_revit_memory_gb()
        triggered_by = None

        if files_processed >= self._max_files_before_warning:
            triggered_by = "File count"
        elif mem_gb is not None and mem_gb >= self._max_memory_gb:
            triggered_by = "Memory"

        if triggered_by:
            self._memory_warning_issued = True
            mem_str = " Memory: {:.1f} GB.".format(mem_gb) if mem_gb else ""
            msg = (
                "[WARNING] {} threshold reached after {} files.{} "
                "Revit may slow down. Consider closing and resuming from checkpoint."
            ).format(triggered_by, files_processed, mem_str)
            return True, msg

        return False, None

    # ------------------------------------------------------------------
    # SAVED TARGETS
    # ------------------------------------------------------------------

    def _get_targets_path(self):
        """Return path to saved targets JSON in %APPDATA%."""
        appdata = os.environ.get('APPDATA', '')
        if not appdata:
            appdata = os.path.expanduser('~')
        return os.path.join(appdata, "CloudUploader", "saved_targets.json")

    def _load_saved_targets(self):
        """Load saved targets from disk. Returns (targets_list, last_used_name)."""
        path = self._get_targets_path()
        if not os.path.exists(path):
            return [], None
        try:
            with io.open(path, 'r', encoding='utf-8') as f:
                data = json.loads(f.read())
            targets = data.get('targets', [])
            last_used = data.get('last_used', None)
            return targets, last_used
        except Exception:
            return [], None

    def _save_targets_file(self, targets, last_used=None):
        """Write saved targets list to disk."""
        path = self._get_targets_path()
        try:
            dir_path = os.path.dirname(path)
            if not os.path.isdir(dir_path):
                os.makedirs(dir_path)
            data = {
                'last_used': last_used,
                'targets': targets
            }
            with io.open(path, 'w', encoding='utf-8') as f:
                f.write(json.dumps(data, indent=2, ensure_ascii=False))
        except Exception as ex:
            self._log("WARNING: could not save targets: {}".format(str(ex)), level="error")

    def _populate_targets_combo(self):
        """Fill the saved targets ComboBox and select last_used."""
        targets, last_used = self._load_saved_targets()
        self._saved_targets = targets

        self.cmb_targets.Items.Clear()
        self.cmb_targets.Items.Add("-- Select saved target --")

        selected_idx = 0
        for i, t in enumerate(targets):
            name = t.get('name', 'Unnamed')
            self.cmb_targets.Items.Add(name)
            if last_used and name == last_used:
                selected_idx = i + 1  # +1 for placeholder item

        self.cmb_targets.SelectedIndex = selected_idx

        # Auto-fill IDs if a real target is selected
        if selected_idx > 0 and selected_idx <= len(targets):
            target = targets[selected_idx - 1]
            self.txt_account_id.Text = target.get('account_id', '')
            self.txt_project_id.Text = target.get('project_id', '')
            self.txt_folder_urn.Text = target.get('folder_urn', '')
            self._update_run_button()

        # Enable/disable delete button and toggle URL panel
        self.btn_delete_target.IsEnabled = selected_idx > 0
        if selected_idx > 0:
            self.pnl_url_parsing.Visibility = Windows.Visibility.Collapsed
        else:
            self.pnl_url_parsing.Visibility = Windows.Visibility.Visible

    def on_saved_target_selected(self, sender, args):
        """Auto-fill IDs from selected saved target. Hide URL panel when target chosen."""
        idx = self.cmb_targets.SelectedIndex
        if idx <= 0 or idx > len(self._saved_targets):
            self.btn_delete_target.IsEnabled = False
            self.pnl_url_parsing.Visibility = Windows.Visibility.Visible
            return

        target = self._saved_targets[idx - 1]
        self.txt_account_id.Text = target.get('account_id', '')
        self.txt_project_id.Text = target.get('project_id', '')
        self.txt_folder_urn.Text = target.get('folder_urn', '')
        self.btn_delete_target.IsEnabled = True
        self.pnl_url_parsing.Visibility = Windows.Visibility.Collapsed
        self._update_run_button()

    def on_save_target(self, sender, args):
        """Save current IDs as a named target."""
        _, _, _, err = self._validate_ids()
        if err:
            forms.alert("Fix ID errors before saving:\n{}".format(err),
                        title="Cannot Save Target")
            return

        name = forms.ask_for_string(
            prompt="Name this target (e.g., 'Project Alpha - Models'):",
            title="Save Target"
        )
        if not name or not name.strip():
            return
        name = name.strip()

        targets, last_used = self._load_saved_targets()

        new_target = {
            'name': name,
            'account_id': self._account_id_text,
            'project_id': self._project_id_text,
            'folder_urn': self._folder_urn_text
        }

        # Check for duplicate name - overwrite if exists
        found = False
        for i, t in enumerate(targets):
            if t.get('name', '') == name:
                targets[i] = new_target
                found = True
                break
        if not found:
            targets.append(new_target)

        self._save_targets_file(targets, last_used=name)
        self._populate_targets_combo()
        self._log("Saved target: '{}'".format(name))

    def on_delete_target(self, sender, args):
        """Remove selected target from saved list."""
        idx = self.cmb_targets.SelectedIndex
        if idx <= 0 or idx > len(self._saved_targets):
            return

        target_name = self._saved_targets[idx - 1].get('name', 'Unnamed')
        confirm = forms.alert(
            "Remove saved target '{}'?".format(target_name),
            title="Delete Target",
            ok=False,
            yes=True,
            no=True
        )
        if not confirm:
            return

        targets, last_used = self._load_saved_targets()
        targets = [t for t in targets if t.get('name', '') != target_name]

        new_last = last_used if last_used != target_name else None
        self._save_targets_file(targets, last_used=new_last)
        self._populate_targets_combo()
        self._log("Removed target: '{}'".format(target_name))

    def _update_last_used(self, name):
        """Update the last_used field in saved targets file."""
        targets, _ = self._load_saved_targets()
        self._save_targets_file(targets, last_used=name)

    # ------------------------------------------------------------------
    # PROPERTIES
    # ------------------------------------------------------------------

    @property
    def _account_id_text(self):
        return self.txt_account_id.Text.strip()

    @property
    def _project_id_text(self):
        return self.txt_project_id.Text.strip()

    @property
    def _folder_urn_text(self):
        return self.txt_folder_urn.Text.strip()

    @property
    def _selected_models(self):
        """Return only checked, enabled ModelItems."""
        return [m for m in self._models if m.is_checked and m.is_enabled]

    # ------------------------------------------------------------------
    # ID VALIDATION (called on every keystroke in ID fields)
    # ------------------------------------------------------------------

    def on_ids_changed(self, sender, args):
        self._update_run_button()

    def _extract_from_acc_url(self, raw_url):
        """
        Parse ACC URL and return (account_id, project_id, folder_urn, error).
        Supports:
        - Folder URL: https://acc.autodesk.com/docs/files/projects/<guid>?folderUrn=<urn>
        - Admin URL:  https://acc.autodesk.com/account-admin/.../accounts/<guid>
        """
        text = (raw_url or "").strip()
        if not text:
            return None, None, None, "Paste an ACC URL first."

        if "://" not in text:
            text = "https://" + text

        try:
            parsed = urlparse(text)
        except Exception:
            return None, None, None, "Could not parse URL."

        if parsed.scheme.lower() not in ('http', 'https'):
            return None, None, None, "Only HTTP/HTTPS URLs are supported."

        path = parsed.path or ""
        query = parse_qs(parsed.query or "", keep_blank_values=True)

        account_id = None
        project_id = None
        folder_urn = None

        # projectId is usually in /projects/{guid}
        project_match = re.search(r"/projects/([0-9a-fA-F\-]{36})", path, re.IGNORECASE)
        if project_match:
            project_id = project_match.group(1)

        # folderUrn is usually in query string
        for key in ("folderUrn", "folderURN", "folderurn"):
            values = query.get(key)
            if values and values[0]:
                folder_urn = values[0].strip()
                break

        # accountId from /accounts/{guid} in Admin URLs
        account_match = re.search(r"/accounts/([0-9a-fA-F\-]{36})", path, re.IGNORECASE)
        if account_match:
            account_id = account_match.group(1)

        # Some links may include hub/account in query string
        if not account_id:
            for key in ("accountId", "hubId", "hubid", "accountid"):
                values = query.get(key)
                if values and values[0]:
                    account_id = values[0].strip()
                    break

        # Decode any URL-encoded values
        if account_id and "%" in account_id:
            account_id = unquote(account_id)
        if folder_urn and "%" in folder_urn:
            folder_urn = unquote(folder_urn)

        if not project_id and not folder_urn and not account_id:
            return None, None, None, "Could not find project, folder, or account in URL."

        return account_id, project_id, folder_urn, None

    def _try_fill_account_from_open_cloud_docs(self, target_project_id=None):
        """
        Try to find accountId (hub) from already-open cloud models in Revit.
        If target_project_id is provided, prefer a cloud model from that project.
        """
        target_norm = _normalize_guid_text(target_project_id)
        active_uidoc = __revit__.ActiveUIDocument

        candidates = []
        if active_uidoc and active_uidoc.Document:
            candidates.append(active_uidoc.Document)

        for doc in app.Documents:
            if doc and doc not in candidates:
                candidates.append(doc)

        for doc in candidates:
            try:
                if not doc.IsModelInCloud:
                    continue
            except Exception:
                continue

            try:
                project_id = doc.GetProjectId()
                hub_id = doc.GetHubId()
            except Exception:
                continue

            if target_norm and _normalize_guid_text(project_id) != target_norm:
                continue

            if hub_id:
                self.txt_account_id.Text = hub_id
                return True, doc.Title

        return False, None

    def _report_id_status(self):
        """Log which fields are filled and which still need attention."""
        filled = []
        missing = []
        for label, field in [("Account ID", self.txt_account_id),
                             ("Project ID", self.txt_project_id),
                             ("Folder URN", self.txt_folder_urn)]:
            if field.Text.strip():
                filled.append(label)
            else:
                missing.append(label)
        if filled:
            self._log("Filled: {}.".format(", ".join(filled)))
        if missing:
            self._log("Still needed: {}.".format(", ".join(missing)))

    def on_parse_folder_url(self, sender, args):
        """Parse ACC Docs folder URL -> fills Project ID + Folder URN."""
        account_id, project_id, folder_urn, err = self._extract_from_acc_url(
            self.txt_folder_url.Text)
        if err:
            forms.alert(err, title="Folder URL Parser")
            return

        if project_id:
            self.txt_project_id.Text = project_id
        if folder_urn:
            self.txt_folder_urn.Text = folder_urn
        if account_id:
            self.txt_account_id.Text = account_id

        # Try to auto-fill Account ID from open cloud models
        if not self.txt_account_id.Text.strip() and project_id:
            found, source_doc = self._try_fill_account_from_open_cloud_docs(project_id)
            if found:
                self._log("Filled Account ID from open cloud model '{}'.".format(source_doc))

        self._report_id_status()
        self._update_run_button()

    def on_parse_admin_url(self, sender, args):
        """Parse ACC Admin URL -> fills Account ID."""
        account_id, project_id, folder_urn, err = self._extract_from_acc_url(
            self.txt_admin_url.Text)
        if err:
            forms.alert(err, title="Admin URL Parser")
            return

        if not account_id:
            forms.alert("Could not find Account ID in this URL.\n\n"
                        "Expected a URL like:\n"
                        "acc.autodesk.com/account-admin/.../accounts/xxxxxxxx-xxxx-...",
                        title="Admin URL Parser")
            return

        self.txt_account_id.Text = account_id
        # Also fill project/folder if present (unlikely but harmless)
        if project_id:
            self.txt_project_id.Text = project_id
        if folder_urn:
            self.txt_folder_urn.Text = folder_urn

        self._report_id_status()
        self._update_run_button()

    def on_use_active_cloud_model(self, sender, args):
        uidoc = __revit__.ActiveUIDocument
        if not uidoc or not uidoc.Document:
            forms.alert("No active Revit document.", title="Cloud Model Helper")
            return

        doc = uidoc.Document
        if not doc.IsModelInCloud:
            forms.alert("Active document is not a cloud model.", title="Cloud Model Helper")
            return

        missing = []
        try:
            hub_id = doc.GetHubId()
        except Exception:
            hub_id = None
        try:
            project_id = doc.GetProjectId()
        except Exception:
            project_id = None
        try:
            folder_urn = doc.GetCloudFolderId(False)
        except Exception:
            folder_urn = None

        if hub_id:
            self.txt_account_id.Text = hub_id
        else:
            missing.append("Account ID")

        if project_id:
            self.txt_project_id.Text = project_id
        else:
            missing.append("Project ID")

        if folder_urn:
            self.txt_folder_urn.Text = folder_urn
        else:
            missing.append("Folder URN")

        if missing:
            self._log("Active cloud model missing: {}.".format(", ".join(missing)))
        else:
            self._log("Filled IDs from active cloud model '{}'.".format(doc.Title))

        self._update_run_button()

    def _validate_ids(self):
        """
        Returns (account_guid, project_guid, folder_urn, error_msg).
        error_msg is None if all valid.
        """
        acct_guid, err = _try_parse_guid(self._account_id_text)
        if err:
            return None, None, None, "Account ID: " + err

        proj_guid, err = _try_parse_guid(self._project_id_text)
        if err:
            return None, None, None, "Project ID: " + err

        ok, err = _validate_folder_urn(self._folder_urn_text)
        if not ok:
            return None, None, None, err

        return acct_guid, proj_guid, self._folder_urn_text.strip(), None

    # ------------------------------------------------------------------
    # BUTTON STATE
    # ------------------------------------------------------------------

    def _set_edit_buttons_enabled(self, enabled):
        """Enable or disable list-editing buttons (prevents re-entrancy during batch)."""
        self.btn_add_files.IsEnabled = enabled
        self.btn_add_folder.IsEnabled = enabled
        self.btn_remove.IsEnabled = enabled
        self.btn_clear.IsEnabled = enabled
        self.btn_load_config.IsEnabled = enabled
        self.btn_resume.IsEnabled = False  # Resume always disabled during batch

    def _update_run_button(self):
        """Enable RUN only when IDs valid and at least one model selected.
        Also show/hide RESUME button based on valid checkpoint."""
        if self._running:
            self.btn_run.IsEnabled = False
            self.btn_resume.IsEnabled = False
            self.btn_resume.Visibility = Windows.Visibility.Collapsed
            return

        acct, proj, folder, err = self._validate_ids()

        if err:
            self.lbl_id_error.Text = err
            self.lbl_id_error.Visibility = Windows.Visibility.Visible
            self.btn_run.IsEnabled = False
            self.btn_resume.IsEnabled = False
            self.btn_resume.Visibility = Windows.Visibility.Collapsed
            return

        self.lbl_id_error.Visibility = Windows.Visibility.Collapsed

        count = len(self._selected_models)
        self.btn_run.Content = "RUN ({} model{})".format(count, '' if count == 1 else 's')
        self.btn_run.IsEnabled = count > 0

        # Check for valid checkpoint to show/hide Resume button
        try:
            checkpoint, _ = self._load_checkpoint()
            if checkpoint:
                file_list = [m.full_path for m in self._selected_models]
                match, _ = self._checkpoint_matches_current(
                    checkpoint, self._account_id_text, self._project_id_text,
                    folder, file_list
                )
                completed_count = len(checkpoint.get('completed_files', {}))
                remaining = count - completed_count
                if match and remaining > 0:
                    self.btn_resume.Content = "RESUME ({} remaining)".format(remaining)
                    self.btn_resume.IsEnabled = True
                    self.btn_resume.Visibility = Windows.Visibility.Visible
                else:
                    self.btn_resume.IsEnabled = False
                    self.btn_resume.Visibility = Windows.Visibility.Collapsed
            else:
                self.btn_resume.IsEnabled = False
                self.btn_resume.Visibility = Windows.Visibility.Collapsed
        except Exception:
            self.btn_resume.IsEnabled = False
            self.btn_resume.Visibility = Windows.Visibility.Collapsed

    # ------------------------------------------------------------------
    # LIST MANAGEMENT
    # ------------------------------------------------------------------

    def _add_paths(self, paths):
        """Add a list of file paths to the model list (deduplicated)."""
        existing = set(os.path.normcase(os.path.abspath(m.full_path)) for m in self._models)
        added = 0
        for p in paths:
            normalized = os.path.normcase(os.path.abspath(p))
            if p.lower().endswith('.rvt') and normalized not in existing:
                item = ModelItem(p)
                self._models.append(item)
                existing.add(normalized)
                added += 1
        self._refresh_list()
        return added

    def _refresh_list(self):
        """Rebind ListView ItemsSource and update count label."""
        self.lst_models.ItemsSource = None
        self.lst_models.ItemsSource = self._models
        pending = len([m for m in self._models if m.is_enabled and m.is_checked])
        total   = len(self._models)
        self.lbl_model_count.Text = "({} of {} selected)".format(pending, total)
        self._update_run_button()

    def on_add_files(self, sender, args):
        dlg = OpenFileDialog()
        try:
            dlg.Title = "Select Revit Models"
            dlg.Filter = "Revit Files (*.rvt)|*.rvt"
            dlg.Multiselect = True
            if dlg.ShowDialog() == DialogResult.OK:
                added = self._add_paths(list(dlg.FileNames))
                self._log("Added {} file(s).".format(added))
        finally:
            dlg.Dispose()

    def on_add_folder(self, sender, args):
        dlg = FolderBrowserDialog()
        try:
            dlg.Description = "Select folder containing RVT files"
            dlg.ShowNewFolderButton = False
            if dlg.ShowDialog() == DialogResult.OK:
                folder = dlg.SelectedPath
                try:
                    rvt_files = [
                        os.path.join(folder, f)
                        for f in os.listdir(folder)
                        if f.lower().endswith('.rvt')
                    ]
                except OSError as ex:
                    forms.alert("Cannot read folder:\n{}".format(str(ex)),
                                title="Folder Scan Failed")
                    return
                added = self._add_paths(rvt_files)
                self._log("Scanned folder: {} file(s) added.".format(added))
        finally:
            dlg.Dispose()

    def on_list_drag_enter(self, sender, args):
        """Show copy cursor when dragging files over the list."""
        if self._running:
            args.Effects = getattr(Windows.DragDropEffects, "None")
            args.Handled = True
            return
        if args.Data.GetDataPresent(Windows.DataFormats.FileDrop):
            args.Effects = Windows.DragDropEffects.Copy
        else:
            args.Effects = getattr(Windows.DragDropEffects, "None")
        args.Handled = True

    def on_list_drop(self, sender, args):
        """Handle drag-drop of files onto the list."""
        if self._running:
            args.Handled = True
            return
        if args.Data.GetDataPresent(Windows.DataFormats.FileDrop):
            dropped = list(args.Data.GetData(Windows.DataFormats.FileDrop))
            rvt_files = [f for f in dropped if f.lower().endswith('.rvt')]
            added = self._add_paths(rvt_files)
            self._log("Dropped {} file(s).".format(added))

    def on_remove_selected(self, sender, args):
        selected = list(self.lst_models.SelectedItems)
        for item in selected:
            if item in self._models:
                self._models.remove(item)
        self._refresh_list()

    def on_clear_all(self, sender, args):
        self._models = []
        self._refresh_list()
        self._log("List cleared.")

    def on_model_check_changed(self, sender, args):
        item = sender.DataContext
        if item:
            item.is_checked = bool(sender.IsChecked or False)
        self._update_run_button()
        count = len(self._selected_models)
        total = len(self._models)
        self.lbl_model_count.Text = "({} of {} selected)".format(count, total)

    # ------------------------------------------------------------------
    # BATCH CONFIG (JSON)
    # ------------------------------------------------------------------

    def on_load_config(self, sender, args):
        """Load a batch config JSON file and populate UI fields."""
        dlg = OpenFileDialog()
        try:
            dlg.Title = "Select Batch Config File"
            dlg.Filter = "JSON Files (*.json)|*.json"
            if dlg.ShowDialog() != DialogResult.OK:
                return
            config_path = dlg.FileName
        finally:
            dlg.Dispose()

        try:
            with io.open(config_path, 'r', encoding='utf-8') as f:
                config = json.loads(f.read())

            # Fill ACC target fields
            if 'account_id' in config:
                self.txt_account_id.Text = config['account_id']
            if 'project_id' in config:
                self.txt_project_id.Text = config['project_id']
            if 'folder_urn' in config:
                self.txt_folder_urn.Text = config['folder_urn']

            # Load files
            added = 0
            if 'files' in config:
                added = self._add_paths(config['files'])

            # Set options
            opts = config.get('options', {})
            if 'enable_worksharing' in opts:
                self.chk_enable_worksharing.IsChecked = bool(opts['enable_worksharing'])
            if 'close_after' in opts:
                self.chk_close_after.IsChecked = bool(opts['close_after'])
            if 'skip_links' in opts:
                self.chk_optimize_worksets.IsChecked = bool(opts['skip_links'])
            if 'optimize_worksets' in opts:
                self.chk_optimize_worksets.IsChecked = bool(opts['optimize_worksets'])
            if 'quiet_mode' in opts:
                self.chk_quiet_mode.IsChecked = bool(opts['quiet_mode'])

            # Load memory warning thresholds (optional top-level keys)
            if 'max_files_before_warning' in config:
                self._max_files_before_warning = int(config['max_files_before_warning'])
            if 'max_memory_gb' in config:
                self._max_memory_gb = float(config['max_memory_gb'])

            self._log("Loaded config: {} file(s) added from {}".format(added, config_path))
        except Exception as ex:
            self._log("ERROR loading config: {}".format(str(ex)), level="error")

    # ------------------------------------------------------------------
    # LOGGING
    # ------------------------------------------------------------------

    def _timestamp(self):
        return datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    def _init_run_log(self):
        """Create a per-run log file under %TEMP%\\CloudUploader."""
        self._close_log_handle()
        try:
            temp_root = os.environ.get('TEMP') or os.environ.get('TMP') or os.getcwd()
            log_dir = os.path.join(temp_root, "CloudUploader")
            if not os.path.isdir(log_dir):
                os.makedirs(log_dir)
            run_tag = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            self._log_file_path = os.path.join(log_dir, "cloud_uploader_v2_{}.log".format(run_tag))
            self._log_file_handle = io.open(self._log_file_path, 'w', encoding='utf-8')
            self._log_file_handle.write(u"Cloud Uploader run log\n")
            self._log_file_handle.write(u"Started: {}\n".format(self._timestamp()))
            self._log_file_handle.write(u"Revit Version: {}\n".format(app.VersionNumber))
            self._log_file_handle.write(u"=" * 60 + u"\n")
            self._log_file_handle.flush()
        except Exception:
            self._log_file_path = None
            self._log_file_handle = None
            self._log("WARNING: Could not create log file. File logging disabled.",
                       level="error")

    def _write_file_log(self, line):
        if not self._log_file_handle:
            return
        try:
            self._log_file_handle.write(line + u"\n")
            self._log_file_handle.flush()
        except Exception:
            pass

    def _start_watchdog(self, operation_name):
        """Write heartbeat messages to disk while a long API call is running."""
        self._stop_watchdog()
        self._watchdog_stop = threading.Event()

        def _watch():
            start = datetime.datetime.now()
            while not self._watchdog_stop.wait(30.0):
                elapsed = (datetime.datetime.now() - start).total_seconds()
                self._write_file_log("[{}] [HEARTBEAT] {} still running ({:.0f}s elapsed)".format(
                    self._timestamp(), operation_name, elapsed))

        self._watchdog_thread = threading.Thread(target=_watch)
        self._watchdog_thread.daemon = True
        self._watchdog_thread.start()

    def _stop_watchdog(self):
        if self._watchdog_thread:
            self._watchdog_stop.set()
            try:
                self._watchdog_thread.join(timeout=5.0)
            except Exception:
                pass
            self._watchdog_thread = None

    def _do_events(self):
        """Pump the Windows message queue so WPF repaints during batch processing."""
        try:
            WinFormsApp.DoEvents()
        except Exception:
            pass

    def _log_exception(self, context, ex):
        self._log("{}: {}".format(context, str(ex)), level="error")
        tb = traceback.format_exc()
        self._write_file_log("[{}] [TRACE] {}".format(self._timestamp(), context))
        for ln in tb.splitlines():
            self._write_file_log("[{}] [TRACE] {}".format(self._timestamp(), ln))

    _MAX_LOG_LINES = 500

    def _log(self, message, prefix="  ", level="info"):
        """Append a line to the progress log TextBlock.

        level: "info"    -- always to disk, UI only in non-quiet mode
               "error"   -- always to disk and UI
               "summary" -- always to disk and UI
        """
        ui_line = prefix + message
        file_line = "[{}] {}".format(self._timestamp(), message)

        # Always write to disk log
        self._write_file_log(file_line)

        # Only write to UI if not quiet, or if level is error/summary
        if not self._quiet or level in ("error", "summary"):
            self._log_lines.append(ui_line)
            trimmed = len(self._log_lines) > self._MAX_LOG_LINES
            if trimmed:
                self._log_lines = self._log_lines[-self._MAX_LOG_LINES:]
                self.txt_log.Text = "\n".join(self._log_lines)
            else:
                current = self.txt_log.Text
                if current:
                    self.txt_log.Text = current + "\n" + ui_line
                else:
                    self.txt_log.Text = ui_line
            # Auto-scroll, throttle DoEvents to every 5 log calls
            self._doevents_counter += 1
            if self._doevents_counter >= 5:
                self.scroll_log.UpdateLayout()
                self.scroll_log.ScrollToEnd()
                self._do_events()
                self._doevents_counter = 0

    def _log_separator(self):
        sep = "-" * 50
        self._write_file_log("[{}] {}".format(self._timestamp(), sep))
        if not self._quiet:
            self._log_lines.append(sep)
            current = self.txt_log.Text
            if current:
                self.txt_log.Text = current + "\n" + sep
            else:
                self.txt_log.Text = sep

    # ------------------------------------------------------------------
    # PROGRESS BAR
    # ------------------------------------------------------------------

    def _set_progress(self, current, total):
        if total > 0:
            self.pb_main.Value = int((float(current) / total) * 100)
        self._do_events()

    # ------------------------------------------------------------------
    # CORE PROCESSING
    # ------------------------------------------------------------------

    def on_run(self, sender, args):
        """Main entry point for batch processing."""
        if self._running:
            return

        self._init_run_log()
        self._log("Run log file: {}".format(self._log_file_path), prefix="")

        acct_guid, proj_guid, folder_urn, err = self._validate_ids()
        if err:
            forms.alert(err, title="Invalid IDs")
            return

        models_to_process = self._selected_models
        if not models_to_process:
            forms.alert("No models selected.", title="Nothing to do")
            return

        # Confirm before running
        confirm = forms.alert(
            "This will upload {} model(s) to ACC.\n\nAccount ID: {}\nProject ID: {}\nFolder: {}\n\nProceed?".format(
                len(models_to_process),
                self._account_id_text,
                self._project_id_text,
                folder_urn
            ),
            title="Confirm Upload",
            ok=False,
            yes=True,
            no=True
        )
        if not confirm:
            return

        # Update last-used saved target
        if self.cmb_targets.SelectedIndex > 0:
            selected_name = self.cmb_targets.Items[self.cmb_targets.SelectedIndex]
            if selected_name:
                self._update_last_used(str(selected_name))

        self._running = True
        self._quiet = bool(self.chk_quiet_mode.IsChecked or False)
        self._memory_warning_issued = False
        self._completed_files_dict = {}
        self._batch_started_at = self._timestamp()
        self._update_run_button()
        self._set_edit_buttons_enabled(False)

        try:
            self._log_separator()
            self._log("Starting batch upload -- {} models".format(
                len(models_to_process)), prefix="", level="summary")

            enable_worksharing = bool(self.chk_enable_worksharing.IsChecked or False)
            close_after        = bool(self.chk_close_after.IsChecked or False)
            optimize_worksets  = bool(self.chk_optimize_worksets.IsChecked or False)

            self._log("Account ID: {}".format(self._account_id_text), prefix="")
            self._log("Project ID: {}".format(self._project_id_text), prefix="")
            self._log("Folder URN: {}".format(folder_urn), prefix="")
            self._log("Enable worksharing: {}".format(enable_worksharing), prefix="")
            self._log("Close after upload: {}".format(close_after), prefix="")
            self._log("Optimize worksets: {}".format(optimize_worksets), prefix="")
            self._log("Quiet mode: {}".format(self._quiet), prefix="")

            batch_settings = {
                'enable_worksharing': enable_worksharing,
                'close_after': close_after,
                'optimize_worksets': optimize_worksets,
                'quiet_mode': self._quiet
            }
            file_list = [m.full_path for m in models_to_process]

            success_count = 0
            error_count   = 0
            skip_count    = 0

            for idx, model_item in enumerate(models_to_process):
                self._set_progress(idx, len(models_to_process))
                self._log("")
                self._log("[{}/{}] {}".format(
                    idx + 1, len(models_to_process), model_item.file_name),
                    prefix="", level="summary")

                result = self._process_one(
                    model_item,
                    acct_guid,
                    proj_guid,
                    folder_urn,
                    enable_worksharing,
                    close_after,
                    optimize_worksets
                )

                if result == "done":
                    success_count += 1
                elif result == "skipped":
                    skip_count += 1
                else:
                    error_count += 1

                # Save checkpoint after each file
                self._completed_files_dict[model_item.full_path] = {
                    'result': result,
                    'timestamp': self._timestamp(),
                    'message': model_item.status
                }
                self._save_checkpoint(
                    str(acct_guid), str(proj_guid), folder_urn,
                    file_list, self._completed_files_dict, batch_settings
                )

                # Check memory/file count warning
                should_warn, warn_msg = self._check_memory_warning(
                    success_count + error_count + skip_count)
                if should_warn:
                    self._log(warn_msg, prefix="", level="error")

            self._set_progress(len(models_to_process), len(models_to_process))
            self._log("")
            self._log_separator()
            self._log("COMPLETE -- {} done, {} skipped, {} errors".format(
                success_count, skip_count, error_count), prefix="", level="summary")
            self._log("Finished. Log file: {}".format(self._log_file_path),
                       prefix="", level="summary")
        except Exception as ex:
            self._log_exception("CRITICAL: Unhandled batch error", ex)
        finally:
            self._running = False
            self._quiet = False
            self._stop_watchdog()
            self._set_edit_buttons_enabled(True)
            self._update_run_button()
            self._refresh_list()
            self._close_log_handle()

    def on_resume(self, sender, args):
        """Resume from checkpoint: skip already-completed files."""
        if self._running:
            return

        self._init_run_log()
        self._log("Run log file: {}".format(self._log_file_path), prefix="")

        acct_guid, proj_guid, folder_urn, err = self._validate_ids()
        if err:
            forms.alert(err, title="Invalid IDs")
            return

        # Load and validate checkpoint
        checkpoint, load_err = self._load_checkpoint()
        if load_err:
            forms.alert("Cannot load checkpoint: {}".format(load_err),
                        title="Resume Failed")
            return

        all_models = self._selected_models
        file_list = [m.full_path for m in all_models]
        match, reason = self._checkpoint_matches_current(
            checkpoint, self._account_id_text, self._project_id_text,
            folder_urn, file_list
        )
        if not match:
            forms.alert(
                "Checkpoint does not match current batch:\n{}".format(reason),
                title="Resume Failed"
            )
            return

        # Filter out already-completed files
        models_to_process = self._filter_resumed_models(all_models, checkpoint)
        self._refresh_list()

        if not models_to_process:
            forms.alert("All models already processed.", title="Nothing to resume")
            return

        # Count previous results
        prev_done = 0
        prev_err = 0
        prev_skip = 0
        for info in checkpoint.get('completed_files', {}).values():
            r = info.get('result', 'error')
            if r == 'done':
                prev_done += 1
            elif r == 'skipped':
                prev_skip += 1
            else:
                prev_err += 1
        prev_total = prev_done + prev_err + prev_skip

        confirm = forms.alert(
            "Resume from checkpoint.\n\n"
            "Previously: {} done, {} errors, {} skipped\n"
            "Remaining: {} model(s)\n\n"
            "Proceed?".format(prev_done, prev_err, prev_skip,
                              len(models_to_process)),
            title="Confirm Resume",
            ok=False,
            yes=True,
            no=True
        )
        if not confirm:
            return

        self._running = True
        self._quiet = bool(self.chk_quiet_mode.IsChecked or False)
        self._memory_warning_issued = False
        self._completed_files_dict = dict(checkpoint.get('completed_files', {}))
        self._batch_started_at = checkpoint.get('created_at', self._timestamp())
        self._update_run_button()
        self._set_edit_buttons_enabled(False)

        try:
            enable_worksharing = bool(self.chk_enable_worksharing.IsChecked or False)
            close_after        = bool(self.chk_close_after.IsChecked or False)
            optimize_worksets  = bool(self.chk_optimize_worksets.IsChecked or False)

            batch_settings = {
                'enable_worksharing': enable_worksharing,
                'close_after': close_after,
                'optimize_worksets': optimize_worksets,
                'quiet_mode': self._quiet
            }

            self._log_separator()
            self._log("RESUMING batch -- {} remaining (of {} total)".format(
                len(models_to_process), len(all_models)), prefix="", level="summary")
            self._log("Previously: {} done, {} errors, {} skipped".format(
                prev_done, prev_err, prev_skip), prefix="")

            success_count = prev_done
            error_count   = prev_err
            skip_count    = prev_skip

            for idx, model_item in enumerate(models_to_process):
                self._set_progress(prev_total + idx, len(all_models))
                self._log("")
                self._log("[{}/{}] {}".format(
                    prev_total + idx + 1, len(all_models),
                    model_item.file_name),
                    prefix="", level="summary")

                result = self._process_one(
                    model_item,
                    acct_guid,
                    proj_guid,
                    folder_urn,
                    enable_worksharing,
                    close_after,
                    optimize_worksets
                )

                if result == "done":
                    success_count += 1
                elif result == "skipped":
                    skip_count += 1
                else:
                    error_count += 1

                # Save checkpoint after each file
                self._completed_files_dict[model_item.full_path] = {
                    'result': result,
                    'timestamp': self._timestamp(),
                    'message': model_item.status
                }
                self._save_checkpoint(
                    str(acct_guid), str(proj_guid), folder_urn,
                    file_list, self._completed_files_dict, batch_settings
                )

                # Check memory/file count warning
                should_warn, warn_msg = self._check_memory_warning(
                    success_count + error_count + skip_count)
                if should_warn:
                    self._log(warn_msg, prefix="", level="error")

            self._set_progress(len(all_models), len(all_models))
            self._log("")
            self._log_separator()
            self._log("COMPLETE -- {} done, {} skipped, {} errors (total)".format(
                success_count, skip_count, error_count), prefix="", level="summary")
            self._log("Finished. Log file: {}".format(self._log_file_path),
                       prefix="", level="summary")
        except Exception as ex:
            self._log_exception("CRITICAL: Unhandled batch error", ex)
        finally:
            self._running = False
            self._quiet = False
            self._stop_watchdog()
            self._set_edit_buttons_enabled(True)
            self._update_run_button()
            self._refresh_list()
            self._close_log_handle()

    def _process_one(self, model_item, acct_guid, proj_guid, folder_urn,
                     enable_worksharing, close_after, optimize_worksets=True):
        """
        Process a single model item.
        Returns: 'done' | 'skipped' | 'error'

        Notes on transaction requirements:
        - EnableWorksharing() must be called OUTSIDE any transaction.
          It clears undo history. We never wrap it in a transaction.
        - SaveAsCloudModel() is not a transacted operation -- it is a
          document-level save operation. No transaction needed.
        - DetachAndPreserveWorksets: avoids Revit prompts when opening workshared
          central files. Has no effect on non-workshared files.
          SaveAsCloudModel works equally on detached copies.

        Workset auto-detection (when optimize_worksets=True):
        - Same Revit version: close all worksets (faster open, less RAM)
        - Version upgrade needed: open all worksets (safe upgrade)
        """
        full_path = model_item.full_path

        # 1. Verify original file still exists
        if not File.Exists(full_path):
            model_item.status = ModelItem.STATUS_MISSING
            self._log("  SKIP -- file not found on disk", level="error")
            return "skipped"

        # 2. Open the document
        opened_doc = None
        should_close = True   # Default: always close. Override only if user wants to keep open.
        result = "error"

        # Auto-detect version upgrade and set workset strategy
        needs_upgrade = False
        upgrade_from = ""
        if optimize_worksets:
            try:
                file_info = BasicFileInfo.Extract(full_path)
                file_version = str(file_info.Format)
                current_version = str(app.VersionNumber)
                file_year = re.search(r'20\d{2}', file_version)
                if file_year and file_year.group() != current_version:
                    needs_upgrade = True
                    upgrade_from = file_year.group()
            except Exception:
                pass  # If detection fails, default to closing worksets

        if optimize_worksets and needs_upgrade:
            self._log("  Opening (all worksets open - upgrading from Revit {})...".format(
                upgrade_from))
        elif optimize_worksets:
            self._log("  Opening (all worksets closed - same version)...")
        else:
            self._log("  Opening...")

        try:
            open_opts = OpenOptions()
            open_opts.DetachFromCentralOption = DetachFromCentralOption.DetachAndPreserveWorksets
            if optimize_worksets and not needs_upgrade:
                ws_config = WorksetConfiguration(WorksetConfigurationOption.CloseAllWorksets)
                open_opts.SetOpenWorksetsConfiguration(ws_config)
            model_path = ModelPathUtils.ConvertUserVisiblePathToModelPath(full_path)
            open_started = datetime.datetime.now()
            self._start_watchdog("OpenDocumentFile: {}".format(model_item.file_name))
            opened_doc = app.OpenDocumentFile(model_path, open_opts)
            self._stop_watchdog()
            open_seconds = (datetime.datetime.now() - open_started).total_seconds()
            self._log("  Opened in {:.1f}s".format(open_seconds))
        except Exception as ex:
            self._stop_watchdog()
            model_item.status = ModelItem.STATUS_ERROR
            self._log_exception("ERROR opening", ex)
            return "error"

        try:
            # 3. Check if already a cloud model
            if opened_doc.IsModelInCloud:
                model_item.status = ModelItem.STATUS_CLOUD
                model_item.is_checked = False
                model_item.is_enabled = False
                self._log("  SKIP -- already a cloud model")
                result = "skipped"
                should_close = True
                return result

            # 4. Optionally enable worksharing BEFORE cloud save
            if enable_worksharing and not opened_doc.IsWorkshared:
                if opened_doc.CanEnableWorksharing():
                    self._log("  Enabling worksharing...")
                    try:
                        opened_doc.EnableWorksharing("Shared Levels and Grids", "Workset1")
                        self._log("  Worksharing enabled.")
                    except Exception as ex:
                        self._log("  WARNING: Could not enable worksharing: {}".format(
                            str(ex)), level="error")
                        self._log("  Continuing with non-workshared upload...")
                else:
                    self._log("  WARNING: Model cannot enable worksharing in current state.",
                              level="error")
                    self._log("  Continuing with non-workshared upload...")

            # 5. Determine model name for cloud
            model_name = Path.GetFileName(full_path)

            # 6. Save as cloud model
            self._log("  Saving to ACC cloud...")
            try:
                save_started = datetime.datetime.now()
                self._start_watchdog("SaveAsCloudModel: {}".format(model_item.file_name))
                opened_doc.SaveAsCloudModel(acct_guid, proj_guid, folder_urn, model_name)
                self._stop_watchdog()
                save_seconds = (datetime.datetime.now() - save_started).total_seconds()
                model_item.status = ModelItem.STATUS_DONE
                self._log("  SUCCESS -- uploaded as '{}' in {:.1f}s".format(
                    model_name, save_seconds))
            except RevitServerUnauthenticatedUserException:
                self._stop_watchdog()
                model_item.status = ModelItem.STATUS_ERROR
                self._log("  ERROR -- not signed into ACC. Sign in via Revit before running.",
                           level="error")
                result = "error"
                should_close = True
                return result
            except RevitServerUnauthorizedException:
                self._stop_watchdog()
                model_item.status = ModelItem.STATUS_ERROR
                self._log("  ERROR -- no permission to upload to this folder/project.",
                           level="error")
                result = "error"
                should_close = True
                return result
            except RevitServerModelAlreadyExistsException:
                self._stop_watchdog()
                model_item.status = ModelItem.STATUS_ERROR
                self._log("  ERROR -- a model with this name already exists in the target folder.",
                           level="error")
                result = "error"
                should_close = True
                return result
            except RevitServerModelNameBreaksConventionException:
                self._stop_watchdog()
                model_item.status = ModelItem.STATUS_ERROR
                self._log("  ERROR -- model name violates ACC project naming convention.",
                           level="error")
                result = "error"
                should_close = True
                return result
            except RevitServerCommunicationException as ex:
                self._stop_watchdog()
                model_item.status = ModelItem.STATUS_ERROR
                self._log("  ERROR -- network/server error: {}".format(str(ex)),
                           level="error")
                result = "error"
                should_close = True
                return result
            except Exception as ex:
                self._stop_watchdog()
                model_item.status = ModelItem.STATUS_ERROR
                self._log_exception("ERROR in SaveAsCloudModel", ex)
                result = "error"
                should_close = True
                return result

            # 7. User chose to keep document open after successful upload
            if not close_after:
                should_close = False

            result = "done"
            return result

        except Exception as ex:
            # Catch-all safety net
            model_item.status = ModelItem.STATUS_ERROR
            self._log_exception("UNEXPECTED ERROR", ex)
            result = "error"
            should_close = True
            return result
        finally:
            self._stop_watchdog()
            if opened_doc is not None and should_close:
                try:
                    opened_doc.Close(False)  # False = do not save local copy again
                    self._log("  Model closed.")
                except Exception as ex:
                    self._log_exception("WARNING: Could not close model", ex)


# ==========================================================================
# ENTRY POINT
# ==========================================================================

if __name__ == '__main__':
    window = CloudUploaderWindowV2()
    try:
        window.show_dialog()
    finally:
        window._stop_watchdog()
        window._close_log_handle()
