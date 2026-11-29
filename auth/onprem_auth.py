import warnings
from exchangelib import Credentials, Account, Configuration, DELEGATE, IMPERSONATION
from exchangelib.winzone import MS_TIMEZONE_TO_IANA_MAP
from config import Config

# Silence non-standard legacy timezone warnings from exchangelib
warnings.filterwarnings('ignore', category=UserWarning, module='exchangelib')

# Map legacy on-prem custom timezones to standard Sydney IANA
MS_TIMEZONE_TO_IANA_MAP['Customized Time Zone'] = "Australia/Sydney"
MS_TIMEZONE_TO_IANA_MAP['(UTC+10:00) Canberra, Melbourne, Sydney'] = "Australia/Sydney"
MS_TIMEZONE_TO_IANA_MAP[''] = "Australia/Sydney"

class OnPremExchangeAuth:
    def __init__(self):
        self.credentials = Credentials(
            username=Config.ONPREM_ADMIN_USER,
            password=Config.ONPREM_ADMIN_PASSWORD
        )
        self.config = Configuration(
            server=Config.ONPREM_EWS_SERVER,
            credentials=self.credentials,
            auth_type=Config.ONPREM_AUTH_TYPE,
            max_connections=max(4, min(24, getattr(Config, "ONPREM_MAX_CONNECTIONS", 16))),
        )

    def configure_pool(self, workers_per_mailbox: int = None, concurrent_users: int = None) -> int:
        """
        Ensures exchangelib's EWS session pool matches active thread concurrency
        instead of remaining at exchangelib's default SESSION_POOLSIZE=1.
        """
        workers = max(1, int(workers_per_mailbox or getattr(Config, "WORKERS_PER_MAILBOX", 6) or 6))
        conc = max(1, int(concurrent_users or 1))
        desired = max(getattr(Config, "ONPREM_MAX_CONNECTIONS", 16), min(24, workers * conc + 4))
        desired = max(4, min(24, desired))
        self.config.max_connections = desired
        try:
            proto = getattr(self.config, "protocol", None)
            if proto is not None and hasattr(proto, "_session_pool_maxsize"):
                proto._session_pool_maxsize = max(proto._session_pool_maxsize or 1, desired)
        except Exception:
            pass
        return desired

    def get_account(self, email_address: str, use_impersonation: bool = False, has_archive: bool = False) -> Account:
        """
        Connects to a specific user's mailbox on the source Exchange server.
        """
        access_type = IMPERSONATION if use_impersonation else DELEGATE
        return Account(
            primary_smtp_address=email_address,
            config=self.config,
            autodiscover=False,
            access_type=access_type
        )
