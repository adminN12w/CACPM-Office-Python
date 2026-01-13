import jwt
import datetime
from dotenv import load_dotenv

# Load the same secret from .env
load_dotenv()
jwt_secret = "cacpm-super-secure-jwt.secret-key-2024-production.ready-1234567890abcdef"

# Create payload
payload = {
    "userId": "test-user-123",
    "email": "test@example.com", 
    "role": "user",
    "exp": datetime.datetime.utcnow() + datetime.timedelta(hours=24)
}

# Generate token
token = jwt.encode(payload, jwt_secret, algorithm="HS256")
print("Copy this token:")
print(f"Bearer {token}")