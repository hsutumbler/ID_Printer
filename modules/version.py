# 版本資訊模組
"""
統一管理程式版本資訊
"""

# 版本號
VERSION_MAJOR = 2
VERSION_MINOR = 3
VERSION_PATCH = 0

# 版本字串
VERSION = f"{VERSION_MAJOR}.{VERSION_MINOR}.{VERSION_PATCH}"

# 版本日期（格式：YYYYMMDD）
VERSION_DATE = "20261223"

# 完整版本字串（用於顯示）
VERSION_STRING = f"v{VERSION}"

# config.ini 沒有填「版次」時，右下角顯示的文字
VERSION_LABEL = f"Ver_{VERSION_MAJOR}_{VERSION_DATE}"

# 應用程式名稱
APP_NAME = "健保卡資料讀取與標籤列印系統"

# 完整標題
APP_TITLE = f"{APP_NAME} {VERSION_STRING}"

