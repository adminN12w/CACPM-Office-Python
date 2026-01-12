#!/usr/bin/env python3
"""
JWT Authentication Verification Script

This script demonstrates JWT token creation, verification, and debugging.
It helps understand why JWT tokens may still appear valid on localhost.
"""

import jwt
import datetime
import time
from typing import Dict, Any, Optional

# Configuration
SECRET_KEY = "your-secret-key-change-in-production"
ALGORITHM = "HS256"

class JWTManager:
    """JWT Token Manager for testing and debugging"""
    
    def __init__(self, secret_key: str = SECRET_KEY, algorithm: str = ALGORITHM):
        self.secret_key = secret_key
        self.algorithm = algorithm
    
    def create_token(self, payload: Dict[str, Any], expires_in_minutes: int = 60) -> str:
        """Create a JWT token with expiration"""
        # Add standard claims
        token_payload = payload.copy()
        now = datetime.datetime.now(datetime.UTC)
        token_payload.update({
            'exp': now + datetime.timedelta(minutes=expires_in_minutes),
            'iat': now,
            'iss': 'localhost',  # issuer
            'aud': 'localhost-users'  # audience
        })
        
        token = jwt.encode(token_payload, self.secret_key, algorithm=self.algorithm)
        return token
    
    def verify_token(self, token: str) -> Optional[Dict[str, Any]]:
        """Verify and decode JWT token"""
        try:
            # Decode with verification
            payload = jwt.decode(
                token, 
                self.secret_key, 
                algorithms=[self.algorithm],
                options={
                    'verify_signature': True,
                    'verify_exp': True,
                    'verify_iat': True,
                    'verify_iss': True,
                    'verify_aud': False,  # Disable audience verification for simplicity
                    'require': ['exp', 'iat', 'iss']
                }
            )
            return payload
        except jwt.ExpiredSignatureError:
            print("❌ Token has expired")
            return None
        except jwt.InvalidTokenError as e:
            print(f"❌ Invalid token: {str(e)}")
            return None
        except Exception as e:
            print(f"❌ Unexpected error: {str(e)}")
            return None
    
    def decode_without_verification(self, token: str) -> Optional[Dict[str, Any]]:
        """Decode token without verification (for debugging)"""
        try:
            return jwt.decode(token, options={"verify_signature": False})
        except Exception as e:
            print(f"❌ Error decoding without verification: {str(e)}")
            return None
    
    def check_token_expiration(self, token: str) -> Dict[str, Any]:
        """Check token expiration status"""
        try:
            # Decode without verification to check expiration
            decoded = jwt.decode(token, options={"verify_signature": False})
            
            if 'exp' in decoded:
                exp_timestamp = decoded['exp']
                current_timestamp = datetime.datetime.now(datetime.UTC).timestamp()
                
                time_remaining = exp_timestamp - current_timestamp
                
                return {
                    'expired': time_remaining <= 0,
                    'expires_at': datetime.datetime.fromtimestamp(exp_timestamp),
                    'time_remaining_seconds': max(0, time_remaining),
                    'time_remaining_human': str(datetime.timedelta(seconds=max(0, time_remaining)))
                }
            else:
                return {'expired': False, 'message': 'No expiration claim found'}
                
        except Exception as e:
            return {'error': str(e)}

def demonstrate_jwt_workflow():
    """Demonstrate complete JWT workflow"""
    print("🔐 JWT Authentication Verification Script")
    print("=" * 50)
    
    # Initialize JWT Manager
    jwt_manager = JWTManager()
    
    # Sample payload
    sample_payload = {
        "user_id": 123,
        "role": "admin",
        "email": "admin@example.com",
        "permissions": ["read", "write", "delete"]
    }
    
    print("\n📝 1. Creating JWT Token")
    print(f"Payload: {sample_payload}")
    
    # Create token
    token = jwt_manager.create_token(sample_payload, expires_in_minutes=5)
    print(f"Generated JWT: {token}")
    print(f"Token length: {len(token)} characters")
    
    print("\n✅ 2. Verifying JWT Token")
    verified_payload = jwt_manager.verify_token(token)
    if verified_payload:
        print(f"✅ Verification successful!")
        print(f"Decoded payload: {verified_payload}")
    else:
        print("❌ Verification failed")
    
    print("\n🔍 3. Token Expiration Check")
    expiration_info = jwt_manager.check_token_expiration(token)
    print(f"Expiration info: {expiration_info}")
    
    print("\n🔓 4. Decoding Without Verification (Debug)")
    unverified_payload = jwt_manager.decode_without_verification(token)
    if unverified_payload:
        print(f"Unverified payload: {unverified_payload}")
    
    print("\n⏰ 5. Testing Expired Token")
    # Create token that expires immediately
    expired_token = jwt_manager.create_token(sample_payload, expires_in_minutes=0)
    time.sleep(1)  # Wait for token to expire
    
    print("Attempting to verify expired token...")
    expired_result = jwt_manager.verify_token(expired_token)
    if expired_result is None:
        print("✅ Correctly identified expired token")
    else:
        print("❌ Failed to detect expired token")
    
    print("\n🚫 6. Testing Invalid Token")
    invalid_token = "invalid.jwt.token"
    print("Attempting to verify invalid token...")
    invalid_result = jwt_manager.verify_token(invalid_token)
    if invalid_result is None:
        print("✅ Correctly identified invalid token")
    else:
        print("❌ Failed to detect invalid token")

def explain_localhost_behavior():
    """Explain why tokens may still appear valid on localhost"""
    print("\n" + "=" * 50)
    print("🌐 Why JWT Tokens Still Appear Valid on Localhost")
    print("=" * 50)
    
    explanations = [
        {
            "title": "1. Token Storage Location",
            "points": [
                "localStorage: Persists across browser sessions until manually cleared",
                "sessionStorage: Persists until browser tab/window is closed",
                "HttpOnly cookies: Not accessible via JavaScript, managed by browser",
                "Server-side sessions: Token stored on server, client has session ID"
            ]
        },
        {
            "title": "2. Cookie Expiration vs Token Expiration",
            "points": [
                "Cookie expiration: Browser-level expiration (can be longer than token)",
                "Token expiration: JWT 'exp' claim (actual security boundary)",
                "Mismatch: Cookie may outlive the token it contains"
            ]
        },
        {
            "title": "3. Backend Validation Behavior",
            "points": [
                "Some backends may skip expiration checking during development",
                "CORS headers may allow token validation from different origins",
                "Development servers may have relaxed security settings"
            ]
        },
        {
            "title": "4. Browser Caching",
            "points": [
                "Browser may cache authenticated responses",
                "Service workers may serve cached content",
                "Hard refresh (Ctrl+F5) often reveals actual authentication state"
            ]
        },
        {
            "title": "5. Development Environment Specifics",
            "points": [
                "localhost may have different security policies",
                "HTTP vs HTTPS: Secure flags may be ignored on HTTP",
                "Development tokens may have longer expiration times"
            ]
        }
    ]
    
    for explanation in explanations:
        print(f"\n{explanation['title']}")
        print("-" * len(explanation['title']))
        for point in explanation['points']:
            print(f"  • {point}")

def provide_troubleshooting_steps():
    """Provide troubleshooting steps for JWT issues"""
    print("\n" + "=" * 50)
    print("🛠️  Troubleshooting JWT Issues")
    print("=" * 50)
    
    steps = [
        "1. Check token expiration: Use the expiration check function above",
        "2. Verify secret key: Ensure frontend and backend use same secret",
        "3. Clear browser storage: Clear localStorage, sessionStorage, and cookies",
        "4. Hard refresh: Use Ctrl+F5 to bypass browser cache",
        "5. Check network requests: Verify JWT is being sent in Authorization header",
        "6. Server logs: Check backend for JWT validation errors",
        "7. CORS settings: Ensure proper CORS configuration for localhost",
        "8. Time sync: Verify server and client clocks are synchronized"
    ]
    
    for step in steps:
        print(f"  {step}")

def main():
    """Main function to run all demonstrations"""
    try:
        demonstrate_jwt_workflow()
        explain_localhost_behavior()
        provide_troubleshooting_steps()
        
        print("\n" + "=" * 50)
        print("📦 Installation Instructions")
        print("=" * 50)
        print("Required packages:")
        print("  pip install PyJWT")
        print("  pip install python-dotenv  # For environment variables")
        print("\nOr install from your existing requirements.txt:")
        print("  pip install -r requirements.txt")
        print("\nNote: PyJWT is already in your requirements.txt!")
        
    except Exception as e:
        print(f"❌ Error running demonstration: {str(e)}")

if __name__ == "__main__":
    main()
