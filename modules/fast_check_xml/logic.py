import json
import base64
import os


def build_payload(xml_path, token):
    """
    Input: Đường dẫn 1 file XML + Token
    Output: JSON chứa 1 phần tử trong mảng arrayFiles
    """
    if not os.path.exists(xml_path):
        return None

    file_name = os.path.basename(xml_path)

    try:
        with open(xml_path, "rb") as f:
            file_bytes = f.read()
            base64_str = base64.b64encode(file_bytes).decode('utf-8')

        # Đóng gói 1 file vào mảng
        payload_dict = {
            "token": token,
            "arrayFiles": [
                {
                    "fileName": file_name,
                    "fileBytes": base64_str
                }
            ]
        }
        return json.dumps(payload_dict, ensure_ascii=False)
    except Exception as e:
        print(f"Lỗi đóng gói {file_name}: {e}")
        return None