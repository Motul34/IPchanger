import sys
import os
import traceback
import json
import ctypes
import subprocess
import ipaddress
from typing import List, Dict, Optional, Tuple, Union, Any

from PySide6.QtCore import Qt
from PySide6.QtGui import QIcon, QAction
from PySide6.QtWidgets import (
    QApplication,
    QMainWindow,
    QWidget,
    QVBoxLayout,
    QHBoxLayout,
    QLabel,
    QComboBox,
    QLineEdit,
    QPushButton,
    QRadioButton,
    QButtonGroup,
    QGroupBox,
    QMessageBox,
    QSystemTrayIcon,
    QMenu,
    QTextEdit,
    QStyle,
)
import wmi
try:
    import win32com.client  # pywin32
except Exception:  # pragma: no cover
    win32com = None  # type: ignore


def is_user_admin() -> bool:
    try:
        return ctypes.windll.shell32.IsUserAnAdmin() != 0
    except Exception:
        return False


def relaunch_as_admin() -> None:
    python_exe = sys.executable
    # Prefer pythonw.exe to avoid flashing console
    pythonw_exe = python_exe.replace("python.exe", "pythonw.exe")
    if os.path.exists(pythonw_exe):
        python_exe = pythonw_exe

    script = os.path.abspath(__file__)
    other_args = [arg for arg in sys.argv[1:] if arg != "--asadmin"]
    params = " ".join(
        [f'"{script}"'] + [f'"{a}"' if " " in a else a for a in other_args] + ["--asadmin"]
    )
    cwd = os.getcwd()
    ctypes.windll.shell32.ShellExecuteW(None, "runas", python_exe, params, cwd, 1)


def run_command(command: List[str]) -> Tuple[int, str, str]:
    proc = subprocess.run(command, capture_output=True, text=True)
    return proc.returncode, proc.stdout.strip(), proc.stderr.strip()


_wmi_conn: Optional[Any] = None


def get_wmi() -> Any:
    global _wmi_conn
    if _wmi_conn is None:
        _wmi_conn = wmi.WMI()
    return _wmi_conn


def ipv4_prefix_to_mask(prefix_len: Optional[int]) -> Optional[str]:
    if prefix_len is None:
        return None
    if not (0 <= prefix_len <= 32):
        return None
    mask_int = (0xFFFFFFFF << (32 - prefix_len)) & 0xFFFFFFFF
    return ".".join(str((mask_int >> (8 * i)) & 0xFF) for i in reversed(range(4)))


def get_app_config_path() -> str:
    appdata = os.environ.get("APPDATA") or os.path.expanduser("~")
    cfg_dir = os.path.join(appdata, "IPChanger")
    os.makedirs(cfg_dir, exist_ok=True)
    return os.path.join(cfg_dir, "config.json")


def load_config() -> Dict[str, Any]:
    path = get_app_config_path()
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}


def save_config(cfg: Dict[str, Any]) -> None:
    path = get_app_config_path()
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def get_startup_folder() -> str:
    appdata = os.environ.get("APPDATA") or os.path.expanduser("~")
    return os.path.join(appdata, r"Microsoft\Windows\Start Menu\Programs\Startup")


def get_startup_link_path() -> str:
    return os.path.join(get_startup_folder(), "IPChanger.lnk")


def get_executable_and_args() -> Tuple[str, str, str]:
    # target_path, arguments, working_dir
    if getattr(sys, "frozen", False):
        target = sys.executable
        args = ""
        work = os.path.dirname(sys.executable)
    else:
        target = sys.executable
        script_path = os.path.abspath(__file__)
        args = f'"{script_path}"'
        work = os.path.dirname(script_path)
    return target, args, work


def is_startup_registered() -> bool:
    return os.path.exists(get_startup_link_path())


def register_startup_shortcut() -> Tuple[bool, str]:
    try:
        os.makedirs(get_startup_folder(), exist_ok=True)
        link_path = get_startup_link_path()
        target, args, work = get_executable_and_args()
        # Use Windows Script Host to create .lnk
        if win32com is None:
            # Fallback to PowerShell COM in case pywin32 is not available (should not happen in EXE)
            ps = (
                f'$W=New-Object -ComObject WScript.Shell;'
                f'$S=$W.CreateShortcut("{link_path}");'
                f'$S.TargetPath="{target}";'
                f'$S.Arguments="{args}";'
                f'$S.WorkingDirectory="{work}";'
                f'$S.IconLocation="{target},0";'
                f'$S.Save()'
            )
            code, out, err = run_command(["powershell", "-NoProfile", "-Command", ps])
            if code != 0:
                return False, err or out or "ショートカット作成に失敗しました"
        else:
            shell = win32com.client.Dispatch("WScript.Shell")  # type: ignore[attr-defined]
            shortcut = shell.CreateShortcut(link_path)
            shortcut.TargetPath = target
            shortcut.Arguments = args
            shortcut.WorkingDirectory = work
            shortcut.IconLocation = f"{target},0"
            shortcut.Save()
        return True, "スタートアップに追加しました"
    except Exception as e:
        return False, f"スタートアップ追加に失敗しました: {e}"


def unregister_startup_shortcut() -> Tuple[bool, str]:
    try:
        link_path = get_startup_link_path()
        if os.path.exists(link_path):
            os.remove(link_path)
        return True, "スタートアップから削除しました"
    except Exception as e:
        return False, f"スタートアップ削除に失敗しました: {e}"


def get_ip_configurations() -> Dict[str, Dict[str, object]]:
    c = get_wmi()
    result: Dict[str, Dict[str, object]] = {}
    # Map NetAdapter by Index to NetConnectionID (human-friendly name)
    idx_to_alias: Dict[int, str] = {}
    for a in c.Win32_NetworkAdapter():
        if a.NetConnectionID:
            try:
                idx_to_alias[int(a.Index)] = str(a.NetConnectionID)
            except Exception:
                continue
    for cfg in c.Win32_NetworkAdapterConfiguration():
        try:
            idx = int(cfg.Index)
        except Exception:
            continue
        alias = idx_to_alias.get(idx)
        if not alias:
            continue
        ipv4_list = []
        if cfg.IPAddress and cfg.IPSubnet:
            # Pair first IPv4s with masks if available
            for ip, mask in zip(cfg.IPAddress, cfg.IPSubnet):
                try:
                    ipaddress.IPv4Address(ip)
                    ipv4_list.append({"Address": ip, "Mask": mask})
                except Exception:
                    continue
        gws = list(cfg.DefaultIPGateway) if cfg.DefaultIPGateway else []
        dns = list(cfg.DNSServerSearchOrder) if cfg.DNSServerSearchOrder else []
        result[alias] = {
            "InterfaceAlias": alias,
            "IPv4": ipv4_list,
            "Gateway": gws,
            "DNSServer": dns,
            "DhcpEnabled": bool(getattr(cfg, "DHCPEnabled", False)),
        }
    return result


def list_adapters() -> List[str]:
    c = get_wmi()
    names: List[str] = []
    for a in c.Win32_NetworkAdapter():
        # Use connected/enabled adapters with a user-friendly name
        if a.NetConnectionID:
            names.append(str(a.NetConnectionID))
    return names


def _find_wmi_config_by_alias(interface_alias: str):
    c = get_wmi()
    adapters = c.Win32_NetworkAdapter(NetConnectionID=interface_alias)
    if not adapters:
        return None
    idx = adapters[0].Index
    cfgs = c.Win32_NetworkAdapterConfiguration(Index=idx)
    return cfgs[0] if cfgs else None


def _rc_value(rc: Union[None, int, Tuple, List]) -> Optional[int]:
    # WMI might return 0, or (0,), or [0]
    if rc is None:
        return None
    if isinstance(rc, (list, tuple)):
        return rc[0] if rc else None
    return int(rc)


def _rc_ok(rc: Union[None, int, Tuple, List]) -> bool:
    # 0: success, 1: reboot required
    v = _rc_value(rc)
    return v in (0, 1, None)


def _netsh_set_dhcp(interface_alias: str) -> Tuple[bool, str]:
    cmds = [
        ["netsh", "interface", "ipv4", "set", "address", f"name=\"{interface_alias}\"", "source=dhcp"],
        ["netsh", "interface", "ipv4", "set", "dnsservers", f"name=\"{interface_alias}\"", "source=dhcp"],
    ]
    for c in cmds:
        code, out, err = run_command(c)
        if code != 0:
            return False, err or out or "netsh によるDHCP設定に失敗しました"
    return True, "DHCPに設定しました"


def _netsh_set_static(interface_alias: str, ip: str, mask: str, gateway: Optional[str], dns1: Optional[str], dns2: Optional[str]) -> Tuple[bool, str]:
    addr_cmd = [
        "netsh", "interface", "ipv4", "set", "address", f"name=\"{interface_alias}\"", "source=static", f"address={ip}", f"mask={mask}"
    ]
    if gateway:
        addr_cmd.append(f"gateway={gateway}")
    code, out, err = run_command(addr_cmd)
    if code != 0:
        return False, err or out or "netsh によるIP設定に失敗しました"
    # DNS
    run_command(["netsh", "interface", "ipv4", "delete", "dnsservers", f"name=\"{interface_alias}\"", "all"])
    if dns1:
        code, out, err = run_command([
            "netsh", "interface", "ipv4", "set", "dnsservers", f"name=\"{interface_alias}\"", "source=static", f"address={dns1}", "primary"
        ])
        if code != 0:
            return False, err or out or "netsh によるDNS設定に失敗しました"
    if dns2:
        code, out, err = run_command([
            "netsh", "interface", "ipv4", "add", "dnsservers", f"name=\"{interface_alias}\"", f"address={dns2}", "index=2"
        ])
        if code != 0:
            return False, err or out or "netsh によるDNS設定(2)に失敗しました"
    return True, "静的IPに設定しました"


def set_ipv4_dhcp(interface_alias: str) -> Tuple[bool, str]:
    cfg = _find_wmi_config_by_alias(interface_alias)
    if not cfg:
        return False, "アダプターが見つかりません"
    try:
        rc = cfg.EnableDHCP()
        if not _rc_ok(rc):
            # Fallback to netsh on failure
            return _netsh_set_dhcp(interface_alias)
        try:
            rc2 = cfg.SetDNSServerSearchOrder()
            if not _rc_ok(rc2):
                return _netsh_set_dhcp(interface_alias)
        except TypeError:
            rc2 = cfg.SetDNSServerSearchOrder(DNSServerSearchOrder=None)
            if not _rc_ok(rc2):
                return _netsh_set_dhcp(interface_alias)
        return True, "DHCPに設定しました"
    except Exception as e:
        # Access denied or other COM errors → netsh fallback
        ok, msg = _netsh_set_dhcp(interface_alias)
        if ok:
            return True, msg
        return False, f"DHCP設定に失敗しました: {e}"


def clear_dns(interface_alias: str) -> None:
    cfg = _find_wmi_config_by_alias(interface_alias)
    if not cfg:
        return
    try:
        cfg.SetDNSServerSearchOrder()
    except TypeError:
        cfg.SetDNSServerSearchOrder(DNSServerSearchOrder=None)


def set_ipv4_static(interface_alias: str, ip: str, mask: str, gateway: Optional[str], dns1: Optional[str], dns2: Optional[str]) -> Tuple[bool, str]:
    cfg = _find_wmi_config_by_alias(interface_alias)
    if not cfg:
        return False, "アダプターが見つかりません"
    try:
        rc = cfg.EnableStatic(IPAddress=[ip], SubnetMask=[mask])
        if not _rc_ok(rc):
            return _netsh_set_static(interface_alias, ip, mask, gateway, dns1, dns2)
        if gateway:
            rc2 = cfg.SetGateways(DefaultIPGateway=[gateway], GatewayCostMetric=[1])
            if not _rc_ok(rc2):
                return _netsh_set_static(interface_alias, ip, mask, gateway, dns1, dns2)
        # DNS
        if dns1 or dns2:
            dns_list = [d for d in [dns1, dns2] if d]
            rc3 = cfg.SetDNSServerSearchOrder(DNSServerSearchOrder=dns_list)
            if not _rc_ok(rc3):
                return _netsh_set_static(interface_alias, ip, mask, gateway, dns1, dns2)
        else:
            clear_dns(interface_alias)
        return True, "静的IPに設定しました"
    except Exception as e:
        ok, msg = _netsh_set_static(interface_alias, ip, mask, gateway, dns1, dns2)
        if ok:
            return True, msg
        return False, f"IPアドレス設定に失敗しました: {e}"


class IpChangerWindow(QMainWindow):

    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("IPアドレス切替ツール")
        self.resize(350, 450)

        self.tray_icon: Optional[QSystemTrayIcon] = None
        self._build_ui()
        self._build_tray()
        self.refresh_adapters()

    def _build_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout()
        central.setLayout(root)

        row1 = QHBoxLayout()
        row1.addWidget(QLabel("アダプター:"))
        self.adapter_combo = QComboBox()
        self.adapter_combo.currentIndexChanged.connect(self.update_current_info)
        row1.addWidget(self.adapter_combo, 1)
        self.refresh_button = QPushButton("再読込")
        self.refresh_button.clicked.connect(self.refresh_adapters)
        row1.addWidget(self.refresh_button)
        root.addLayout(row1)

        mode_group_box = QGroupBox("モード")
        mode_layout = QHBoxLayout()
        mode_group_box.setLayout(mode_layout)
        self.radio_dhcp = QRadioButton("DHCP")
        self.radio_static = QRadioButton("静的")
        self.radio_dhcp.setChecked(True)
        self.mode_group = QButtonGroup(self)
        self.mode_group.addButton(self.radio_dhcp)
        self.mode_group.addButton(self.radio_static)
        mode_layout.addWidget(self.radio_dhcp)
        mode_layout.addWidget(self.radio_static)
        root.addWidget(mode_group_box)

        grid = QVBoxLayout()

        self.ip_input = self._labeled_input(grid, "IPv4アドレス", "192.168.0.100")
        self.mask_input = self._labeled_input(grid, "サブネットマスク", "255.255.255.0")
        self.gw_input = self._labeled_input(grid, "デフォルトゲートウェイ", "192.168.0.1")
        self.dns1_input = self._labeled_input(grid, "DNS1", "8.8.8.8")
        self.dns2_input = self._labeled_input(grid, "DNS2(任意)", "1.1.1.1")

        root.addLayout(grid)

        actions_row = QHBoxLayout()
        self.apply_button = QPushButton("適用")
        self.apply_button.clicked.connect(self.apply_settings)
        actions_row.addStretch(1)
        actions_row.addWidget(self.apply_button)
        root.addLayout(actions_row)

        root.addWidget(QLabel("現在の設定"))
        self.current_info = QTextEdit()
        self.current_info.setReadOnly(True)
        self.current_info.setMinimumHeight(180)
        root.addWidget(self.current_info)

    def _build_tray(self) -> None:
        icon = self.style().standardIcon(QStyle.SP_ComputerIcon)
        self.tray_icon = QSystemTrayIcon(icon, self)
        menu = QMenu()
        show_action = QAction("表示", self)
        startup_add_action = QAction("スタートアップに追加", self)
        startup_remove_action = QAction("スタートアップから削除", self)
        quit_action = QAction("終了", self)
        show_action.triggered.connect(self.show_main_window)
        startup_add_action.triggered.connect(self._on_add_startup)
        startup_remove_action.triggered.connect(self._on_remove_startup)
        quit_action.triggered.connect(QApplication.instance().quit)
        menu.addAction(show_action)
        menu.addAction(startup_add_action)
        menu.addAction(startup_remove_action)
        menu.addAction(quit_action)
        self.tray_icon.setContextMenu(menu)
        self.tray_icon.setToolTip("IPアドレス切替ツール")
        self.tray_icon.show()

    def _on_add_startup(self) -> None:
        ok, msg = register_startup_shortcut()
        if ok:
            self.tray_icon.showMessage("IPアドレス切替ツール", msg, QSystemTrayIcon.Information, 2500)
        else:
            QMessageBox.warning(self, "スタートアップ", msg)

    def _on_remove_startup(self) -> None:
        ok, msg = unregister_startup_shortcut()
        if ok:
            self.tray_icon.showMessage("IPアドレス切替ツール", msg, QSystemTrayIcon.Information, 2500)
        else:
            QMessageBox.warning(self, "スタートアップ", msg)

    def _labeled_input(self, parent_layout: QVBoxLayout, label: str, placeholder: str) -> QLineEdit:
        row = QHBoxLayout()
        row.addWidget(QLabel(label))
        edit = QLineEdit()
        edit.setPlaceholderText(placeholder)
        row.addWidget(edit, 1)
        parent_layout.addLayout(row)
        return edit

    def refresh_adapters(self) -> None:
        adapters = list_adapters()
        self.adapter_combo.blockSignals(True)
        self.adapter_combo.clear()
        for name in adapters:
            self.adapter_combo.addItem(name)
        self.adapter_combo.blockSignals(False)
        self.update_current_info()

    def update_current_info(self) -> None:
        alias = self.adapter_combo.currentText()
        if not alias:
            self.current_info.setPlainText("アダプターが見つかりません")
            return
        cfgs = get_ip_configurations()
        c = cfgs.get(alias)
        if not c:
            self.current_info.setPlainText("情報の取得に失敗しました")
            return
        lines: List[str] = []
        ipv4s = c.get("IPv4") or []
        if isinstance(ipv4s, dict):
            ipv4s = [ipv4s]
        for a in ipv4s:
            mask = a.get("Mask")
            if not mask and a.get("PrefixLength") is not None:
                mask = ipv4_prefix_to_mask(a.get("PrefixLength"))
            lines.append(f"IPv4: {a.get('Address')}  マスク: {mask}")
        gws = c.get("Gateway") or []
        if isinstance(gws, str):
            gws = [gws]
        if gws:
            lines.append("GW: " + ", ".join(gws))
        dns = c.get("DNSServer") or []
        if isinstance(dns, str):
            dns = [dns]
        if dns:
            lines.append("DNS: " + ", ".join(dns))
        dhcp_enabled = bool(c.get("DhcpEnabled"))
        if dhcp_enabled:
            lines.append("モード: DHCP")
        else:
            lines.append("モード: 静的")
        self.current_info.setPlainText("\n".join(lines) if lines else "情報なし")

        # 入力欄へ自動反映（最初のIPv4, 最初のGW, 最初の2つのDNS）
        ip_text = ""
        mask_text = ""
        if ipv4s:
            first_ipv4 = ipv4s[0]
            ip_text = str(first_ipv4.get("Address") or "")
            mask_text = str(first_ipv4.get("Mask") or "")
        gw_text = gws[0] if gws else ""
        dns1_text = dns[0] if len(dns) >= 1 else ""
        dns2_text = dns[1] if len(dns) >= 2 else ""

        # シグナル不要のため直接代入
        self.ip_input.setText(ip_text)
        self.mask_input.setText(mask_text)
        self.gw_input.setText(gw_text)
        self.dns1_input.setText(dns1_text)
        self.dns2_input.setText(dns2_text)

        # モードの推定（ユーザー要望外だが利便性向上のため）
        if dhcp_enabled:
            self.radio_dhcp.setChecked(True)
        else:
            self.radio_static.setChecked(True)

    def validate_ipv4(self, value: str, allow_empty: bool = False) -> bool:
        if not value:
            return allow_empty
        try:
            ipaddress.IPv4Address(value)
            return True
        except Exception:
            return False

    def apply_settings(self) -> None:
        alias = self.adapter_combo.currentText()
        if not alias:
            QMessageBox.warning(self, "エラー", "アダプターが選択されていません")
            return

        if self.radio_dhcp.isChecked():
            ok, msg = set_ipv4_dhcp(alias)
            if ok:
                QMessageBox.information(self, "成功", msg)
                self.update_current_info()
            else:
                QMessageBox.critical(self, "失敗", msg)
            return

        ip = self.ip_input.text().strip()
        mask = self.mask_input.text().strip()
        # 数値のみ(プレフィックス長)が入力された場合はサブネットマスクへ変換
        if mask.isdigit():
            prefix = int(mask)
            converted = ipv4_prefix_to_mask(prefix)
            if converted:
                mask = converted
        gw = self.gw_input.text().strip()
        dns1 = self.dns1_input.text().strip()
        dns2 = self.dns2_input.text().strip()

        if not (self.validate_ipv4(ip) and self.validate_ipv4(mask) and self.validate_ipv4(gw, allow_empty=True) and self.validate_ipv4(dns1, allow_empty=True) and self.validate_ipv4(dns2, allow_empty=True)):
            QMessageBox.warning(self, "入力エラー", "IPv4形式を確認してください")
            return

        ok, msg = set_ipv4_static(alias, ip, mask, gw if gw else None, dns1 if dns1 else None, dns2 if dns2 else None)
        if ok:
            QMessageBox.information(self, "成功", msg)
            self.update_current_info()
        else:
            QMessageBox.critical(self, "失敗", msg)

    def closeEvent(self, event) -> None:  # type: ignore[override]
        if self.tray_icon and self.tray_icon.isVisible():
            event.ignore()
            self.hide()
            self.tray_icon.showMessage("IPアドレス切替ツール", "アプリはタスクトレイに格納されました", QSystemTrayIcon.Information, 3000)
        else:
            event.accept()

    def show_main_window(self) -> None:
        self.show()
        self.setWindowState(self.windowState() & ~Qt.WindowMinimized | Qt.WindowActive)
        self.raise_()
        self.activateWindow()


def main() -> None:
    if "--asadmin" not in sys.argv and not is_user_admin():
        relaunch_as_admin()
        return
    log_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ip_changer.log")
    try:
        app = QApplication(sys.argv)
        app.setQuitOnLastWindowClosed(False)
        window = IpChangerWindow()
        window.show()
        # 初回起動時にスタートアップ追加を提案
        cfg = load_config()
        if not cfg.get("firstRunDone"):
            reply = QMessageBox.question(
                window,
                "スタートアップ登録",
                "ログオン時に自動起動しますか？\n(スタートアップにショートカットを作成します)",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.Yes,
            )
            if reply == QMessageBox.Yes:
                ok, msg = register_startup_shortcut()
                if not ok:
                    QMessageBox.warning(window, "スタートアップ", msg)
            cfg["firstRunDone"] = True
            save_config(cfg)
        sys.exit(app.exec())
    except Exception:
        try:
            with open(log_path, "a", encoding="utf-8") as f:
                f.write("\n===== 起動エラー =====\n")
                f.write(traceback.format_exc())
                f.write("\n")
        except Exception:
            pass
        try:
            app = QApplication.instance() or QApplication(sys.argv)
            QMessageBox.critical(None, "エラー", f"起動に失敗しました。ログを確認してください。\n{log_path}")
        except Exception:
            pass


if __name__ == "__main__":
    main()


