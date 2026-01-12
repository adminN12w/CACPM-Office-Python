#!/usr/bin/env python3
"""
Simple JWT Token Tester
Use this script to test specific JWT tokens from your application
"""

import jwt
import datetime
from jwt_verification import JWTManager

def test_specific_token(token_string: str):
    """Test a specific JWT token"""
    print(f"🔍 Testing Token: {token_string[:50]}...")
    
    jwt_manager = JWTManager()
    
    # Check expiration without verification
    print("\n📅 Expiration Check:")
    expiration_info = jwt_manager.check_token_expiration(token_string)
    for key, value in expiration_info.items():
        print(f"  {key}: {value}")
    
    # Decode without verification
    print("\n🔓 Decoded Payload (No Verification):")
    unverified = jwt_manager.decode_without_verification(token_string)
    if unverified:
        for key, value in unverified.items():
            print(f"  {key}: {value}")
    
    # Verify with secret key
    print("\n✅ Verification with Secret Key:")
    verified = jwt_manager.verify_token(token_string)
    if verified:
        print("  ✅ Token is valid!")
        for key, value in verified.items():
            print(f"  {key}: {value}")
    else:
        print("  ❌ Token verification failed")

if __name__ == "__main__":
    # Example usage - replace with your actual token
    example_token = "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJ1c2VyX2lkIjoxMjMsInJvbGUiOiJhZG1pbiIsImVtYWlsIjoiYWRtaW5AZXhhbXBsZS5jb20iLCJwZXJtaXNzaW9ucyI6WyJyZWFkIiwid3JpdGUiLCJkZWxldGUiXSwiZXhwIjoxNzY3OTUzMDY1LCJpYXQiOjE3Njc5NTI3NjUsImlzcyI6ImxvY2FsaG9zdCIsImF1ZCI6ImxvY2FsaG9zdC11c2VycyJ9.FKpSMRWlJ2PwK5sTHhMR520J-JTQmD5EWUkRpXRyivQ"
    
    print("🧪 JWT Token Tester")
    print("Paste your token below or press Enter to test the example token:")
    
    user_token = input("Token: ").strip()
    
    if not user_token:
        user_token = example_token
        print("Using example token...")
    
    test_specific_token(user_token)
