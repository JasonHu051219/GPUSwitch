import os
import sys
import winreg
from dataclasses import dataclass

from .config import GPU_VALUE_MAP


@dataclass(slots=True)
class GpuEntry:
    path: str
    gpu_index: int
    ask: bool


class GpuPreferences:
    REG_PATH = r'Software\Microsoft\DirectX\UserGpuPreferences'
    AUTOSTART_PATH = r'Software\Microsoft\Windows\CurrentVersion\Run'
    AUTOSTART_NAME = 'GPUSwitch'

    def list_entries(self):
        entries = []
        try:
            key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, self.REG_PATH, 0, winreg.KEY_READ)
            index = 0
            while True:
                try:
                    path, value, _ = winreg.EnumValue(key, index)
                except OSError:
                    break
                index += 1
                if not isinstance(value, str):
                    continue

                cleaned = value.replace('ASK', '')
                entries.append(GpuEntry(
                    path=path,
                    gpu_index=GPU_VALUE_MAP.get(cleaned, 0),
                    ask='ASK' in value,
                ))
            winreg.CloseKey(key)
        except OSError:
            pass
        return entries

    def set_preference(self, path, gpu_index, ask):
        value = f'GpuPreference={int(gpu_index)};'
        if ask:
            value += 'ASK'
        key = winreg.CreateKey(winreg.HKEY_CURRENT_USER, self.REG_PATH)
        try:
            winreg.SetValueEx(key, path, 0, winreg.REG_SZ, value)
        finally:
            winreg.CloseKey(key)

    def delete(self, path):
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, self.REG_PATH, 0, winreg.KEY_SET_VALUE)
        try:
            winreg.DeleteValue(key, path)
        finally:
            winreg.CloseKey(key)

    def rename_path(self, old_path, new_path):
        """Move a preference entry to a new executable path."""
        if old_path.lower() == new_path.lower():
            return
        key = winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            self.REG_PATH,
            0,
            winreg.KEY_READ | winreg.KEY_SET_VALUE,
        )
        try:
            value, value_type = winreg.QueryValueEx(key, old_path)
            winreg.SetValueEx(key, new_path, 0, value_type, value)
            winreg.DeleteValue(key, old_path)
        finally:
            winreg.CloseKey(key)

    def is_autostart_enabled(self):
        try:
            key = winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                self.AUTOSTART_PATH,
                0,
                winreg.KEY_READ,
            )
            try:
                winreg.QueryValueEx(key, self.AUTOSTART_NAME)
            finally:
                winreg.CloseKey(key)
            return True
        except OSError:
            return False

    def set_autostart(self, enabled):
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, self.AUTOSTART_PATH, 0, winreg.KEY_WRITE)
        try:
            if enabled:
                winreg.SetValueEx(
                    key,
                    self.AUTOSTART_NAME,
                    0,
                    winreg.REG_SZ,
                    self._autostart_command(),
                )
            else:
                try:
                    winreg.DeleteValue(key, self.AUTOSTART_NAME)
                except OSError:
                    pass
        finally:
            winreg.CloseKey(key)

    @staticmethod
    def _autostart_command():
        executable = sys.executable
        if getattr(sys, 'frozen', False):
            return f'"{executable}" --minimized'

        pythonw = os.path.join(os.path.dirname(executable), 'pythonw.exe')
        if os.path.exists(pythonw):
            executable = pythonw
        script = os.path.abspath(sys.argv[0])
        return f'"{executable}" "{script}" --minimized'
