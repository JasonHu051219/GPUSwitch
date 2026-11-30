ORGANIZATION_NAME = 'GPUSwitch'
APPLICATION_NAME = 'GPUSwitch'
APP_VERSION = '1.2.0-rc1'

GITHUB_URL = 'https://github.com/JasonHu051219/GPUSwitch'
RELEASES_URL = f'{GITHUB_URL}/releases'
ISSUES_URL = f'{GITHUB_URL}/issues'

GPU_LABELS = ('系统默认', '省电 (集显)', '高性能 (独显)')
GPU_VALUE_MAP = {
    'GpuPreference=0;': 0,
    'GpuPreference=1;': 1,
    'GpuPreference=2;': 2,
}

DEFAULT_COOLDOWN_SECONDS = 10
MIN_COOLDOWN_SECONDS = 3
MAX_COOLDOWN_SECONDS = 120
MONITOR_POLL_INTERVAL = 1.0
