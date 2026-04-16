"""
Outlook IMAP 邮箱验证码提取工具
通过 OAuth2 (XOAUTH2) 认证登录 Outlook IMAP，自动提取最新邮件中的验证码。

输入格式（心蓝格式）：邮箱----密码----clientid----授权码(Refresh Token)
"""

import imaplib
import email
import requests
import re
import time
from email.header import decode_header
from html.parser import HTMLParser


# ============================================================
# 配置区域
# ============================================================

TOKEN_URL = "https://login.microsoftonline.com/common/oauth2/v2.0/token"
IMAP_HOST = "outlook.office365.com"
IMAP_PORT = 993

# 验证码正则 - 匹配独立的 6 位数字（优先）和 4-6 位数字
OTP_PATTERN = re.compile(r"\b(\d{6})\b")
OTP_PATTERN_LOOSE = re.compile(r"\b(\d{4,6})\b")

# 检查最新邮件数量
CHECK_MAIL_COUNT = 15

# 网络请求超时（秒）
REQUEST_TIMEOUT = 15

# 重试配置
MAX_RETRIES = 6
RETRY_INTERVAL = 5

# 【可选】发件人过滤关键词 - 留空则不过滤
SENDER_FILTER_KEYWORDS = []
# 【可选】主题过滤关键词 - 留空则不过滤
SUBJECT_FILTER_KEYWORDS = []


# ============================================================
# HTML 文本提取器
# ============================================================

class HTMLTextExtractor(HTMLParser):
    def __init__(self):
        super().__init__()
        self._text_parts = []
        self._skip = False

    def handle_starttag(self, tag, attrs):
        if tag in ("script", "style"):
            self._skip = True

    def handle_endtag(self, tag):
        if tag in ("script", "style"):
            self._skip = False

    def handle_data(self, data):
        if not self._skip:
            self._text_parts.append(data)

    def get_text(self):
        return " ".join(self._text_parts)


def strip_html(html_str):
    extractor = HTMLTextExtractor()
    try:
        extractor.feed(html_str)
        return extractor.get_text()
    except Exception:
        return re.sub(r'<[^>]+>', ' ', html_str)


# ============================================================
# 核心功能函数
# ============================================================

def parse_account_string(account_str):
    """解析心蓝格式: 邮箱----密码----clientid----授权码"""
    account_str = account_str.strip().rstrip('$')
    parts = account_str.split('----')
    if len(parts) != 4:
        print(f"[错误] 账号格式不正确，期望 4 段，实际 {len(parts)} 段")
        return None
    return [p.strip() for p in parts]


def get_access_token(client_id, refresh_token):
    """用 Refresh Token 换取 Access Token"""
    payload = {
        "client_id": client_id,
        "refresh_token": refresh_token,
        "grant_type": "refresh_token",
        "scope": "https://outlook.office.com/.default offline_access",
    }
    try:
        print("[信息] 正在请求 Access Token ...")
        resp = requests.post(TOKEN_URL, data=payload, timeout=REQUEST_TIMEOUT)
        resp.raise_for_status()
        token_data = resp.json()
        access_token = token_data.get("access_token")
        if access_token:
            print("[信息] Access Token 获取成功")
            return access_token
        print(f"[错误] 响应中无 access_token: {token_data}")
        return None
    except requests.exceptions.Timeout:
        print("[错误] 请求 Access Token 超时")
    except requests.exceptions.HTTPError as e:
        print(f"[错误] HTTP 错误: {e}")
        try:
            err = resp.json()
            print(f"  -> {err.get('error')}: {err.get('error_description', '')}")
        except Exception:
            pass
    except requests.exceptions.RequestException as e:
        print(f"[错误] 请求异常: {e}")
    return None


def generate_xoauth2_string(user, access_token):
    return f"user={user}\x01auth=Bearer {access_token}\x01\x01"


def decode_header_value(value):
    """安全解码邮件头"""
    if not value:
        return ""
    parts = decode_header(value)
    result = []
    for part, charset in parts:
        if isinstance(part, bytes):
            try:
                result.append(part.decode(charset or "utf-8", errors="ignore"))
            except Exception:
                result.append(part.decode("utf-8", errors="ignore"))
        else:
            result.append(part)
    return "".join(result)


def extract_body(msg):
    """提取邮件正文纯文本，自动处理 multipart / Base64 / QP / HTML"""
    body_parts = []
    if msg.is_multipart():
        for part in msg.walk():
            content_type = part.get_content_type()
            disposition = str(part.get("Content-Disposition", ""))
            if "attachment" in disposition:
                continue
            if content_type in ("text/plain", "text/html"):
                payload = part.get_payload(decode=True)
                if payload:
                    charset = part.get_content_charset() or "utf-8"
                    text = payload.decode(charset, errors="ignore")
                    if content_type == "text/html":
                        text = strip_html(text)
                    body_parts.append(text)
    else:
        payload = msg.get_payload(decode=True)
        if payload:
            charset = msg.get_content_charset() or "utf-8"
            text = payload.decode(charset, errors="ignore")
            if msg.get_content_type() == "text/html":
                text = strip_html(text)
            body_parts.append(text)
    return "\n".join(body_parts)


def extract_otp_from_text(text):
    """从文本中提取验证码，优先匹配 6 位，其次 4-6 位"""
    if not text:
        return ""
    match = OTP_PATTERN.search(text)
    if match:
        return match.group(1)
    match = OTP_PATTERN_LOOSE.search(text)
    if match:
        return match.group(1)
    return ""


def recipient_matches(msg, target_email):
    """检查邮件收件人是否匹配目标邮箱"""
    if not target_email:
        return True
    target = target_email.lower()
    for header in ("To", "Cc", "Delivered-To"):
        val = decode_header_value(msg.get(header, ""))
        if target in val.lower():
            return True
    return False


def should_process_mail(sender, subject):
    """根据过滤关键词判断是否处理"""
    if SENDER_FILTER_KEYWORDS:
        if not any(kw.lower() in sender.lower() for kw in SENDER_FILTER_KEYWORDS):
            return False
    if SUBJECT_FILTER_KEYWORDS:
        if not any(kw.lower() in subject.lower() for kw in SUBJECT_FILTER_KEYWORDS):
            return False
    return True


# ============================================================
# IMAP 连接与邮件扫描
# ============================================================

def scan_mailbox(email_addr, access_token, target_email=None):
    """
    连接 IMAP，扫描最新邮件，提取验证码。
    优先从标题提取，标题没有再从正文提取。
    
    返回: (验证码字符串, 是否成功连接)
    """
    mail = None
    try:
        print(f"[信息] 连接 IMAP {IMAP_HOST}:{IMAP_PORT} ...")
        mail = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT)

        auth_string = generate_xoauth2_string(email_addr, access_token)
        mail.authenticate("XOAUTH2", lambda x: auth_string.encode("utf-8"))
        print("[信息] IMAP 认证成功")

        mail.select("INBOX")
        status, messages = mail.search(None, "ALL")
        if status != "OK" or not messages[0]:
            print("[信息] 收件箱为空")
            return "", True

        mail_ids = messages[0].split()
        check_count = min(CHECK_MAIL_COUNT, len(mail_ids))
        latest_ids = list(reversed(mail_ids[-check_count:]))
        print(f"[信息] 共 {len(mail_ids)} 封邮件，检查最新 {check_count} 封")

        # 第一轮：从标题提取验证码（快速）
        print("\n--- 第一轮：从标题提取 ---")
        for idx, mail_id in enumerate(latest_ids, 1):
            try:
                # 只取 HEADER 节省带宽
                status, msg_data = mail.fetch(mail_id, "(BODY[HEADER])")
                if status != "OK":
                    continue
                for part in msg_data:
                    if not isinstance(part, tuple):
                        continue
                    msg = email.message_from_bytes(part[1])

                    # 收件人匹配
                    if target_email and not recipient_matches(msg, target_email):
                        continue

                    sender = decode_header_value(msg.get("From", ""))
                    subject = decode_header_value(msg.get("Subject", ""))

                    if not should_process_mail(sender, subject):
                        continue

                    otp = extract_otp_from_text(subject)
                    if otp:
                        print(f"  [{idx}] 主题: {subject}")
                        print(f"\n[成功] 从标题提取到验证码: {otp}")
                        return otp, True
            except Exception as e:
                print(f"  [{idx}] 解析头部出错: {e}")

        # 第二轮：从正文提取验证码
        print("\n--- 第二轮：从正文提取 ---")
        for idx, mail_id in enumerate(latest_ids, 1):
            try:
                status, msg_data = mail.fetch(mail_id, "(RFC822)")
                if status != "OK":
                    continue
                for part in msg_data:
                    if not isinstance(part, tuple):
                        continue
                    msg = email.message_from_bytes(part[1])

                    if target_email and not recipient_matches(msg, target_email):
                        continue

                    sender = decode_header_value(msg.get("From", ""))
                    subject = decode_header_value(msg.get("Subject", ""))
                    print(f"  [{idx}] {sender} | {subject}")

                    if not should_process_mail(sender, subject):
                        print(f"  [{idx}] 不符合过滤条件，跳过")
                        continue

                    body = extract_body(msg)
                    otp = extract_otp_from_text(body)
                    if otp:
                        print(f"\n[成功] 从正文提取到验证码: {otp}")
                        return otp, True
                    else:
                        print(f"  [{idx}] 未找到验证码")
            except Exception as e:
                print(f"  [{idx}] 解析邮件出错: {e}")

        print("\n[信息] 所有邮件均未找到验证码")
        return "", True

    except imaplib.IMAP4.error as e:
        print(f"[错误] IMAP 认证/操作失败: {e}")
        return "", False
    except (ConnectionRefusedError, TimeoutError) as e:
        print(f"[错误] 连接失败: {e}")
        return "", False
    except Exception as e:
        print(f"[错误] 未知异常: {type(e).__name__}: {e}")
        return "", False
    finally:
        if mail:
            try:
                mail.close()
            except Exception:
                pass
            try:
                mail.logout()
            except Exception:
                pass


# ============================================================
# 主入口函数
# ============================================================

def get_verification_code(account_str, target_email=None, max_retries=MAX_RETRIES,
                          retry_interval=RETRY_INTERVAL, initial_wait=0):
    """
    主函数：解析账号 -> OAuth2 认证 -> IMAP 登录 -> 提取验证码。
    支持重试等待机制（验证码邮件可能有延迟）。
    
    参数:
        account_str: 心蓝格式字符串
        target_email: 目标收件人邮箱（用于过滤，None 则不过滤）
        max_retries: 最大重试次数
        retry_interval: 重试间隔（秒）
        initial_wait: 首次扫描前等待秒数（等验证码邮件到达）
    
    返回: 验证码字符串，未找到返回 None
    """
    parsed = parse_account_string(account_str)
    if not parsed:
        return None
    email_addr, password, client_id, refresh_token = parsed
    print(f"\n{'='*50}")
    print(f"[信息] 账号: {email_addr}")
    if target_email:
        print(f"[信息] 目标收件人: {target_email}")
    print(f"{'='*50}")

    # 获取 Access Token
    access_token = get_access_token(client_id, refresh_token)
    if not access_token:
        print("[错误] 无法获取 Access Token，流程终止")
        return None

    # 首次等待
    if initial_wait > 0:
        print(f"[信息] 等待 {initial_wait} 秒后开始扫描...")
        time.sleep(initial_wait)

    # 带重试的邮件扫描
    for attempt in range(1, max_retries + 1):
        print(f"\n--- 第 {attempt}/{max_retries} 次扫描 ---")
        otp, connected = scan_mailbox(email_addr, access_token, target_email)
        if otp:
            return otp
        if not connected:
            print("[错误] 连接失败，不再重试")
            return None
        if attempt < max_retries:
            print(f"[信息] 未找到验证码，{retry_interval} 秒后重试...")
            time.sleep(retry_interval)

    print("\n[信息] 已达最大重试次数，未找到验证码")
    return None


# ============================================================
# 测试运行
# ============================================================

if __name__ == "__main__":
    # 心蓝格式: 邮箱----密码----clientid----授权码(Refresh Token)
    # test_account = 'MatthewRodriguez8287@outlook.com----yovg7973----dbc8e03a-b00c-46bd-ae65-b683e7707cb0----M.C515_BL2.0.U.-CvrEX9Zr2P1f!2qLAA4HsU4PctIIXjYepn1xMnJ0SdYFTOk8fR*mK3N*!kF!JEFsy!N7xI8aiBWjrvSpQqCsL8IC!S0ujkxXIevMgtOU50k7yzMHMyR1YgLvHBDJeDLfC6pCsXk1ySv1WBgRvyxg*xa292NY3VFcKfpIokcyZAOEKDfzPpQTWzg0!Lr6GjZoJedf8*ILnZBjDtRrQI4meDp2zzlElW!yHXhBLFUIe1B0l6HdU4Lq!UV2FvJ9JSqakhciQPdFLRhrv08WeLlMTbxi!ElCGXUw0sxst2C8wRiNkh1t4PMft3KT1sNvMzo0KdJs7z30JOTSH2yhEKPyHUWidK7tfUa8Bh9jeucyJ!xFQJpZ0M0E5Np6xlL3987*sNaESl16cek!ZKsqDK2tbP8$'
    test_account = 'NicholeMurray9978@outlook.com----mxvbzbm456846----dbc8e03a-b00c-46bd-ae65-b683e7707cb0----M.C530_SN1.0.U.-CiM*v0UpF2ssWMSPxs9UHJ8RjaXZFQ!cFdAorM1QofABJyHkPttu4Hu!Pqle!6XhHc2omaZ*bAFKHhAKxDT5cINUDDHJmZNuoop2cuBg9rSEd*GiExHZ6Rs4pWhthq*6HjTja4YYUKoPZHnqMrM2WWhjT6DU5w!IoZL!ZpB8jjiIhinTZI0eH4UlUIsW3IjAExLJnVLVpoF4RGXbxzBQDkmfalB!if1egBZw6BrOic*CJMxNqR*M1uq5B9h*aLIxvHaLOAAMLHJ5EEjp0TpAJrhMXq0ws3fbpVJDldCaScy*t7Qt7uEAxoU7OMDM6eo!KJN2bP5MlTcCLWUXxCO3B8KsMBxY!Ze5QpuFXAYrVkknejlJ2ZZ!FJLw!UGVzFL8twSJ18hLZFLIiVEEftYHOnM$'
        # 单次扫描测试（不重试）
    code = get_verification_code(test_account, max_retries=1)
    if code:
        print(f"\n最终结果 -> 验证码: {code}")
    else:
        print("\n最终结果 -> 未能提取到验证码")
