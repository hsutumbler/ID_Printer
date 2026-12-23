# 資料處理模組
import datetime
from .logger import logger, mask_name

class DataProcessingError(Exception):
    """資料處理錯誤"""
    pass

class DataProcessor:
    def __init__(self):
        logger.info("資料處理模組初始化完成")

    def process_raw_data(self, raw_data):
        """
        處理從健保卡讀取到的原始資料。
        raw_data 是一個字典，包含從 SDK 取得的資訊。
        """
        try:
            logger.info("開始處理原始健保卡資料")
            
            patient_id = raw_data.get("ID_NUMBER", "").strip()
            patient_name = raw_data.get("FULL_NAME", "").strip()
            
            # 驗證身分證字號格式 (簡單驗證)
            if not patient_id or len(patient_id) != 10:
                raise DataProcessingError("身分證字號格式不正確")
            
            # 驗證姓名
            if not patient_name:
                raise DataProcessingError("姓名資料不完整")
            
            # 處理出生年月日（採用民國年格式）
            raw_dob = raw_data.get("BIRTH_DATE", "").strip()
            if raw_dob and len(raw_dob) >= 7:
                try:
                    if len(raw_dob) == 8:
                        # YYYYMMDD 格式（西元年），轉換為民國年
                        dob_obj = datetime.datetime.strptime(raw_dob, "%Y%m%d")
                        roc_year = dob_obj.year - 1911
                        patient_dob = f"{roc_year:03d}/{dob_obj.month:02d}/{dob_obj.day:02d}"
                    elif len(raw_dob) == 7:
                        # 民國年 YYYMMDD 格式，保持民國年格式
                        roc_year = int(raw_dob[:3])
                        month = int(raw_dob[3:5])
                        day = int(raw_dob[5:7])
                        patient_dob = f"{roc_year:03d}/{month:02d}/{day:02d}"
                    else:
                        # 其他格式嘗試解析
                        if "/" in raw_dob:
                            patient_dob = raw_dob
                        else:
                            patient_dob = "格式不明"
                except ValueError:
                    logger.warning(f"出生年月日格式錯誤: {raw_dob}")
                    patient_dob = "格式錯誤"
            else:
                logger.warning("出生年月日資料不完整")
                patient_dob = "資料不完整"
            
            # 處理性別資訊 (GNT 可能提供)
            patient_sex = raw_data.get("SEX", "").strip()
            if patient_sex:
                # 標準化性別顯示
                if patient_sex in ["1", "M", "男", "Male"]:
                    patient_sex = "男"
                elif patient_sex in ["2", "F", "女", "Female"]:
                    patient_sex = "女"
                else:
                    patient_sex = "未知"
            else:
                patient_sex = ""
            
            # 處理健保卡號後四碼
            card_number = raw_data.get("CARD_NUMBER", "").strip()
            if card_number and len(card_number) >= 4:
                # 取得後四碼
                card_no_last4 = card_number[-4:]
            else:
                card_no_last4 = ""

            processed_data = {
                "chart_no": "",  # 病歷號（從健保卡讀不到，需手動輸入）
                "id": patient_id,
                "name": patient_name,
                "dob": patient_dob,
                "sex": patient_sex,
                "card_no": card_no_last4,
                "read_time": datetime.datetime.now().strftime("%Y/%m/%d %H:%M:%S")
            }
            
            logger.info(f"資料處理完成，病人: {mask_name(patient_name)}")
            return processed_data
            
        except Exception as e:
            logger.error(f"處理原始資料失敗: {e}")
            raise DataProcessingError(f"處理原始資料失敗: {e}")

    def validate_patient_data(self, patient_data):
        """驗證病人資料的完整性"""
        required_fields = ["id", "name", "dob"]
        for field in required_fields:
            if not patient_data.get(field):
                return False, f"缺少必要欄位: {field}"
        return True, "資料驗證通過"
