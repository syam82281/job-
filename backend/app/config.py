from pydantic_settings import BaseSettings, SettingsConfigDict

class Settings(BaseSettings):
    database_url: str = "mysql+pymysql://verification_app:change_me@db:3306/verification_master?charset=utf8mb4"
    secret_key: str = "development-only-change-this-secret-key"
    access_token_expire_minutes: int = 60
    admin_username: str = "admin"
    admin_password: str = "ChangeMe-Immediately-123!"
    cors_origins: str = "http://localhost:8080,http://localhost:5173"
    max_upload_mb: int = 20
    model_config = SettingsConfigDict(env_file=".env", extra="ignore")

    @property
    def origins(self):
        return [x.strip() for x in self.cors_origins.split(",") if x.strip()]

settings = Settings()
