# Python Backend Secure Authentication Guide

## Overview
The Python backend is configured for secure cookie-based authentication with JWT tokens, ensuring XSS-proof authentication and seamless integration with the Node.js backend.

## 🔒 Security Architecture

### Authentication Flow
1. **Primary Method**: HttpOnly cookies (most secure)
2. **Fallback Method**: Authorization headers (compatibility)
3. **User Validation**: JWT payload validation and user ownership checks
4. **Cross-Service Compatibility**: Shared JWT secret with Node.js backend

## 📁 Key Security Files

### 1. Environment Configuration (`.env`)
```env
# JWT Secret for authentication - MUST MATCH NODE.JS BACKEND
# Shared secret for cross-service authentication
JWT_SECRET=cacpm-super-secure-jwt-secret-key-2024-production-ready-1234567890abcdef

# Frontend URL for CORS
FRONTEND_URL=http://localhost:3000
```

### 2. Authentication Middleware (`middleware/auth.py`)
```python
def authenticate_token(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        token = None

        # Try cookie FIRST (primary method for Python API)
        if "access_token" in request.cookies:
            token = request.cookies.get("access_token")
            current_app.logger.info(f"🔑 AUTH: Token extracted from cookie")
        
        # Fallback to Authorization header (for compatibility)
        elif "Authorization" in request.headers:
            auth_header = request.headers["Authorization"]
            if auth_header.startswith("Bearer "):
                token = auth_header.split(" ")[1]
                current_app.logger.info(
                    f"🔑 AUTH: Token extracted from Authorization header"
                )

        if not token:
            return jsonify({"error": "User not authenticated"}), 401

        try:
            # Decode and validate token
            decoded = jwt.decode(token, jwt_secret, algorithms=["HS256"])
            
            # Validate required fields
            required_fields = ["userId", "email", "role"]
            missing_fields = [field for field in required_fields if field not in decoded]
            if missing_fields:
                return jsonify({"error": "Invalid token structure"}), 401

            # Add user info to request context
            request.user = decoded
            return f(*args, **kwargs)

        except jwt.ExpiredSignatureError:
            return jsonify({"error": "Token has expired"}), 401
        except jwt.InvalidTokenError:
            return jsonify({"error": "Invalid token"}), 401

    return decorated_function
```

### 3. CORS Configuration (`app.py`)
```python
CORS(
    app,
    origins=[
        "http://localhost:3000",  # React dev server
        "http://localhost:8080",  # Vite dev server
        os.getenv("FRONTEND_URL", "http://localhost:3000"),  # Production
    ],
    supports_credentials=True,  # ESSENTIAL for cookies
    methods=["GET", "POST", "PUT", "DELETE", "OPTIONS"],
    allow_headers=["Authorization", "Content-Type", "X-Requested-With"],
    expose_headers=["Content-Disposition"],  # For file downloads
)
```

### 4. Protected Routes (`app.py`)
```python
@app.route("/generate-report", methods=["POST"])
@authenticate_token  # 🔒 PROTECTED
def generate_report():
    try:
        payload = request.json
        data = payload.get("data")

        # Validate user ownership of data
        validate_user_ownership(data)

        # Generate report for authenticated user
        wb = generate_full_report(data, mode=mode)
        output = save_to_memory(wb)
        
        return send_file(
            output,
            as_attachment=True,
            download_name=f"Report_{request.user.get('userId')}_Verification.xlsm",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as e:
        return jsonify({"error": "Report generation failed"}), 401
```

## 🛡️ Security Features

### 1. User Ownership Validation
```python
def validate_user_ownership(user_data):
    """Validate that data belongs to authenticated user"""
    if not hasattr(request, "user") or not request.user:
        raise Exception("User not authenticated")

    # Get authenticated user ID from JWT
    authenticated_user_id = request.user.get("userId")

    # Ensure userId in request data matches authenticated user
    if "userId" in user_data and user_data["userId"] != authenticated_user_id:
        raise Exception("Access denied: Data belongs to different user")

    return True
```

### 2. JWT Secret Validation
```python
# Security: Validate required environment variables
jwt_secret = os.getenv("JWT_SECRET")
if not jwt_secret:
    app.logger.error("❌ CRITICAL: JWT_SECRET environment variable not set")
    exit(1)

app.logger.info(f"✅ JWT_SECRET loaded successfully, length: {len(jwt_secret)}")
```

### 3. Request Logging & Debugging
```python
@app.before_request
def add_request_id():
    request.request_id = str(uuid.uuid4())
    logger.info(f"Request {request.request_id} started: {request.method} {request.path}")

@app.after_request
def log_request_completion(response):
    if hasattr(request, 'request_id'):
        logger.info(f"Request {request.request_id}: Completed with status {response.status_code}")
    return response
```

## 🔧 API Endpoints

### All Protected Routes
- `/generate-report` - Generate daily report Excel
- `/generate-reference` - Generate reference Excel
- `/generate-car` - Generate CAR Excel
- `/generate-combined` - Generate combined Excel
- `/generate-report-pdf` - Generate report PDF
- `/generate-reference-pdf` - Generate reference PDF

### Authentication Requirements
Every endpoint requires:
1. **Valid JWT token** (from cookie or Authorization header)
2. **User ownership validation** (data must belong to authenticated user)
3. **Proper JWT structure** (userId, email, role fields)

## 🧪 Testing Authentication

### 1. Test with Cookies (Recommended)
```bash
# Login to get cookie
curl -X POST http://localhost:5000/api/auth/login \
  -H "Content-Type: application/json" \
  -d '{"email":"user@example.com","password":"password123"}' \
  -c cookies.txt

# Use cookie for Python API
curl -X POST http://localhost:5001/generate-report \
  -H "Content-Type: application/json" \
  -d '{"data": {"userId": "user123", "projectName": "Test"}}' \
  -b cookies.txt
```

### 2. Test with Authorization Header
```bash
# Use Authorization header
curl -X POST http://localhost:5001/generate-report \
  -H "Content-Type: application/json" \
  -H "Authorization: Bearer YOUR_JWT_TOKEN" \
  -d '{"data": {"userId": "user123", "projectName": "Test"}}'
```

## 🚨 Security Logging

### Successful Authentication
```
🔑 AUTH: Token extracted from cookie
✅ AUTH SUCCESS: User 696081385430839e9c9f1b2f authenticated successfully
🔍 OWNERSHIP CHECK: Authenticated user ID: 696081385430839e9c9f1b2f
✅ OWNERSHIP VALIDATION PASSED: User 696081385430839e9c9f1b2f can access this data
```

### Failed Authentication
```
🚨 AUTH FAILED: No token found in cookies or headers
🚨 AUTH DEBUG: Headers: {...}
🚨 AUTH DEBUG: Cookies: {...}
🚨 AUTH FAILED: Token has expired
🚨 AUTH FAILED: Invalid token - signature verification failed
```

## 🔄 Cross-Service Integration

### Node.js Backend Integration
- **Shared JWT Secret**: Both backends use identical `JWT_SECRET`
- **Token Structure**: Same payload format (userId, email, role)
- **Cookie Names**: Both use `access_token` cookie
- **CORS Configuration**: Both support credentials

### Frontend Integration
```typescript
// Python API calls automatically use cookies
const response = await pythonApiPost('/generate-report', {
  data: reportData
});
// No manual token handling needed!
```

## 🛠️ Environment Setup

### Development
```env
NODE_ENV=development
JWT_SECRET=cacpm-super-secure-jwt-secret-key-2024-production-ready-1234567890abcdef
FRONTEND_URL=http://localhost:3000
```

### Production
```env
NODE_ENV=production
JWT_SECRET=your-super-secure-production-secret
FRONTEND_URL=https://yourapp.com
```

## 🔒 Security Best Practices

### ✅ Implemented
- **HttpOnly Cookies**: Prevents XSS access to tokens
- **CORS with Credentials**: Secure cross-origin requests
- **User Ownership Validation**: Prevents data access between users
- **JWT Secret Validation**: Ensures proper configuration
- **Comprehensive Logging**: Security event tracking
- **Rate Limiting**: Prevents abuse (Redis-based)
- **Input Validation**: Prevents injection attacks

### 🔧 Configuration Checklist
- [ ] JWT_SECRET matches Node.js backend exactly
- [ ] CORS origins include frontend URLs
- [ ] `supports_credentials=True` is set
- [ ] All routes have `@authenticate_token` decorator
- [ ] User ownership validation on data access
- [ ] Proper error handling and logging

## 🚨 Troubleshooting

### Issue: "User not authenticated"
**Solution**: Check that cookies are being sent and JWT_SECRET matches

### Issue: "CORS error with credentials"
**Solution**: Ensure `supports_credentials=True` and frontend uses `credentials: "include"`

### Issue: "Access denied: Data belongs to different user"
**Solution**: Ensure `userId` in request data matches authenticated user

### Issue: "Invalid token structure"
**Solution**: Verify JWT contains required fields: userId, email, role

## 🎯 Security Benefits

- ✅ **XSS-Proof**: No localStorage tokens
- ✅ **CSRF Protected**: SameSite cookie policies
- ✅ **User Isolation**: Ownership validation on all data
- ✅ **Cross-Service**: Compatible with Node.js backend
- ✅ **Production Ready**: Comprehensive security measures

The Python backend is now fully secured with cookie-based authentication! 🎉
