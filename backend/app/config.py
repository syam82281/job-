from pydantic_settings import BaseSettings, SettingsConfigDict
from sqlalchemy.engine import make_url

class Settings(BaseSettings):
    database_url: str = ""
    secret_key: str = ""
    access_token_expire_minutes: int = 60
    admin_username: str = "admin"
    admin_password: str = ""
    mysql_password: str = ""
    mysql_root_password: str = ""
    cors_origins: str = "http://localhost:8080,http://localhost:5173"
    trusted_hosts: str = "localhost,127.0.0.1,verification-web,backend"
    app_env: str = "development"
    max_upload_mb: int = 20
    model_config = SettingsConfigDict(env_file=".env", extra="ignore")

    @property
    def origins(self):
        return [x.strip() for x in self.cors_origins.split(",") if x.strip()]

    @property
    def trusted_host_list(self):
        return [x.strip() for x in self.trusted_hosts.split(",") if x.strip()]

    @property
    def is_production(self):
        return self.app_env.strip().lower() == "production"

    def validate_security(self):
        is_placeholder = lambda value: value.strip().lower().startswith(("replace_", "replace-", "change_", "change-", "development-only"))
        if len(self.secret_key) < 32 or is_placeholder(self.secret_key):
            raise RuntimeError("SECRET_KEY must be a unique random value of at least 32 characters")
        if self.access_token_expire_minutes < 5 or self.access_token_expire_minutes > 240:
            raise RuntimeError("ACCESS_TOKEN_EXPIRE_MINUTES must be between 5 and 240")
        if self.max_upload_mb < 1 or self.max_upload_mb > 20:
            raise RuntimeError("MAX_UPLOAD_MB must be between 1 and 20")
        if self.is_production:
            weak_values = {"admin", "admin@123", "change_me", "change_root_me", "change_this_database_password", "change_this_root_password", "replace-with-a-random-secret"}
            if len(self.admin_password) < 16 or len(self.admin_password.encode("utf-8")) > 72 or self.admin_password.lower() in weak_values or is_placeholder(self.admin_password):
                raise RuntimeError("Production requires a unique ADMIN_PASSWORD of 16 to 72 characters (maximum 72 UTF-8 bytes)")
            if len(self.mysql_password) < 24 or self.mysql_password.lower() in weak_values or is_placeholder(self.mysql_password):
                raise RuntimeError("Production requires a unique MYSQL_PASSWORD of at least 24 characters")
            if len(self.mysql_root_password) < 24 or self.mysql_root_password.lower() in weak_values or is_placeholder(self.mysql_root_password):
                raise RuntimeError("Production requires a unique MYSQL_ROOT_PASSWORD of at least 24 characters")
            try:
                database_password = make_url(self.database_url).password
            except Exception as exc:
                raise RuntimeError("DATABASE_URL is not a valid SQLAlchemy URL") from exc
            if not database_password or database_password != self.mysql_password:
                raise RuntimeError("DATABASE_URL password must match MYSQL_PASSWORD")
            if self.mysql_password == self.mysql_root_password:
                raise RuntimeError("MYSQL_PASSWORD and MYSQL_ROOT_PASSWORD must be different")
            if not self.trusted_host_list or "*" in self.trusted_host_list:
                raise RuntimeError("Production requires an explicit TRUSTED_HOSTS allowlist")
            if not self.origins or "*" in self.origins:
                raise RuntimeError("Production requires explicit CORS_ORIGINS")

settings = Settings()
