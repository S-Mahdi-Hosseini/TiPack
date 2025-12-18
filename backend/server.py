from fastapi import FastAPI, APIRouter, HTTPException, UploadFile, File, Form, Depends
from fastapi.staticfiles import StaticFiles
from fastapi.security import HTTPBearer, HTTPAuthorizationCredentials
from dotenv import load_dotenv
from starlette.middleware.cors import CORSMiddleware
from motor.motor_asyncio import AsyncIOMotorClient
import os
import logging
from pathlib import Path
from pydantic import BaseModel, Field, ConfigDict
from typing import List, Optional
import uuid
from datetime import datetime, timezone, timedelta
import bcrypt
import jwt
import zipfile
import io
from openpyxl import load_workbook
import shutil

ROOT_DIR = Path(__file__).parent
load_dotenv(ROOT_DIR / '.env')

# MongoDB connection
mongo_url = os.environ['MONGO_URL']
client = AsyncIOMotorClient(mongo_url)
db = client[os.environ['DB_NAME']]

# JWT Secret
JWT_SECRET = os.environ.get('JWT_SECRET', 'tipack-secret-key-change-in-production')
JWT_ALGORITHM = 'HS256'

# Create uploads directory
UPLOADS_DIR = ROOT_DIR / 'uploads'
PHOTOS_DIR = UPLOADS_DIR / 'photos'
TEMP_DIR = UPLOADS_DIR / 'temp'
PHOTOS_DIR.mkdir(parents=True, exist_ok=True)
TEMP_DIR.mkdir(parents=True, exist_ok=True)

# Create the main app
app = FastAPI()

# Create a router with the /api prefix
api_router = APIRouter(prefix="/api")

# Security
security = HTTPBearer()

# Models
class UserLogin(BaseModel):
    username: str
    password: str

class UserCreate(BaseModel):
    username: str
    password: str

class UserResponse(BaseModel):
    model_config = ConfigDict(extra="ignore")
    username: str
    role: str

class PasswordChange(BaseModel):
    username: str
    new_password: str

class Photo(BaseModel):
    model_config = ConfigDict(extra="ignore")
    sku: str
    photo_path: str

class Product(BaseModel):
    model_config = ConfigDict(extra="ignore")
    sku: str
    name: str
    code: str
    quantity: int
    status: str = "not_completed"
    completed_by: Optional[str] = None

class Task(BaseModel):
    model_config = ConfigDict(extra="ignore")
    task_id: str
    task_name: str
    created_at: str
    products: List[Product]

class ProductStatusUpdate(BaseModel):
    status: str
    completed_by: str

# Helper functions
def hash_password(password: str) -> str:
    return bcrypt.hashpw(password.encode('utf-8'), bcrypt.gensalt()).decode('utf-8')

def verify_password(password: str, hashed: str) -> bool:
    return bcrypt.checkpw(password.encode('utf-8'), hashed.encode('utf-8'))

def create_token(username: str, role: str) -> str:
    payload = {
        'username': username,
        'role': role,
        'exp': datetime.now(timezone.utc) + timedelta(days=7)
    }
    return jwt.encode(payload, JWT_SECRET, algorithm=JWT_ALGORITHM)

async def get_current_user(credentials: HTTPAuthorizationCredentials = Depends(security)):
    try:
        token = credentials.credentials
        payload = jwt.decode(token, JWT_SECRET, algorithms=[JWT_ALGORITHM])
        username = payload.get('username')
        role = payload.get('role')
        if not username:
            raise HTTPException(status_code=401, detail="Invalid token")
        return {'username': username, 'role': role}
    except jwt.ExpiredSignatureError:
        raise HTTPException(status_code=401, detail="Token expired")
    except jwt.InvalidTokenError:
        raise HTTPException(status_code=401, detail="Invalid token")

async def require_admin(current_user: dict = Depends(get_current_user)):
    if current_user['role'] != 'admin':
        raise HTTPException(status_code=403, detail="Admin access required")
    return current_user

# Initialize admin user
async def init_admin():
    admin = await db.users.find_one({'username': 'admin'})
    if not admin:
        await db.users.insert_one({
            'username': 'admin',
            'password': hash_password('admin'),
            'role': 'admin'
        })
        logging.info('Admin user created')

# Routes
@api_router.post("/auth/login")
async def login(user: UserLogin):
    db_user = await db.users.find_one({'username': user.username}, {'_id': 0})
    if not db_user or not verify_password(user.password, db_user['password']):
        raise HTTPException(status_code=401, detail="Invalid credentials")
    
    token = create_token(db_user['username'], db_user['role'])
    return {
        'token': token,
        'username': db_user['username'],
        'role': db_user['role']
    }

@api_router.get("/auth/me", response_model=UserResponse)
async def get_me(current_user: dict = Depends(get_current_user)):
    return UserResponse(username=current_user['username'], role=current_user['role'])

@api_router.get("/users", response_model=List[UserResponse])
async def get_users(current_user: dict = Depends(require_admin)):
    users = await db.users.find({}, {'_id': 0, 'password': 0}).to_list(1000)
    return [UserResponse(**user) for user in users]

@api_router.post("/users", response_model=UserResponse)
async def create_user(user: UserCreate, current_user: dict = Depends(require_admin)):
    existing = await db.users.find_one({'username': user.username})
    if existing:
        raise HTTPException(status_code=400, detail="Username already exists")
    
    await db.users.insert_one({
        'username': user.username,
        'password': hash_password(user.password),
        'role': 'user'
    })
    return UserResponse(username=user.username, role='user')

@api_router.delete("/users/{username}")
async def delete_user(username: str, current_user: dict = Depends(require_admin)):
    if username == 'admin':
        raise HTTPException(status_code=400, detail="Cannot delete admin user")
    
    result = await db.users.delete_one({'username': username})
    if result.deleted_count == 0:
        raise HTTPException(status_code=404, detail="User not found")
    
    return {'message': 'User deleted successfully'}

@api_router.post("/users/change-password")
async def change_password(data: PasswordChange, current_user: dict = Depends(require_admin)):
    result = await db.users.update_one(
        {'username': data.username},
        {'$set': {'password': hash_password(data.new_password)}}
    )
    if result.matched_count == 0:
        raise HTTPException(status_code=404, detail="User not found")
    
    return {'message': 'Password changed successfully'}

@api_router.post("/photos/upload")
async def upload_photos(file: UploadFile = File(...), current_user: dict = Depends(require_admin)):
    if not file.filename.endswith('.zip'):
        raise HTTPException(status_code=400, detail="Only ZIP files are allowed")
    
    # Read zip file
    contents = await file.read()
    zip_file = zipfile.ZipFile(io.BytesIO(contents))
    
    uploaded_count = 0
    for filename in zip_file.namelist():
        if filename.lower().endswith(('.jpg', '.jpeg')):
            # Extract SKU from filename (remove extension)
            sku = Path(filename).stem
            
            # Extract and save file
            photo_data = zip_file.read(filename)
            photo_path = PHOTOS_DIR / f"{sku}.jpg"
            photo_path.write_bytes(photo_data)
            
            # Update database
            await db.photos.update_one(
                {'sku': sku},
                {'$set': {'sku': sku, 'photo_path': f"/uploads/photos/{sku}.jpg"}},
                upsert=True
            )
            uploaded_count += 1
    
    return {'message': f'Uploaded {uploaded_count} photos successfully'}

@api_router.post("/tasks/upload")
async def upload_task(file: UploadFile = File(...), current_user: dict = Depends(require_admin)):
    if not file.filename.endswith(('.xlsx', '.xls')):
        raise HTTPException(status_code=400, detail="Only Excel files are allowed")
    
    # Read excel file
    contents = await file.read()
    workbook = load_workbook(io.BytesIO(contents))
    sheet = workbook.active
    
    # Parse products (skip header row)
    products = []
    rows = list(sheet.iter_rows(values_only=True))
    
    # Skip header
    for row in rows[1:]:
        if row[0]:  # If SKU exists
            products.append({
                'sku': str(row[0]),
                'name': str(row[1]) if row[1] else '',
                'code': str(row[2]) if row[2] else '',
                'quantity': int(row[3]) if row[3] else 1,
                'status': 'not_completed',
                'completed_by': None
            })
    
    if not products:
        raise HTTPException(status_code=400, detail="No valid products found in Excel file")
    
    # Create task
    task_id = str(uuid.uuid4())
    task = {
        'task_id': task_id,
        'task_name': file.filename,
        'created_at': datetime.now(timezone.utc).isoformat(),
        'products': products
    }
    
    await db.tasks.insert_one(task)
    
    return {'message': 'Task created successfully', 'task_id': task_id, 'products_count': len(products)}

@api_router.get("/tasks", response_model=List[Task])
async def get_tasks(current_user: dict = Depends(get_current_user)):
    tasks = await db.tasks.find({}, {'_id': 0}).sort('created_at', -1).to_list(1000)
    return [Task(**task) for task in tasks]

@api_router.get("/tasks/{task_id}", response_model=Task)
async def get_task(task_id: str, current_user: dict = Depends(get_current_user)):
    task = await db.tasks.find_one({'task_id': task_id}, {'_id': 0})
    if not task:
        raise HTTPException(status_code=404, detail="Task not found")
    return Task(**task)

@api_router.put("/tasks/{task_id}/products/{product_index}")
async def update_product_status(
    task_id: str,
    product_index: int,
    data: ProductStatusUpdate,
    current_user: dict = Depends(get_current_user)
):
    task = await db.tasks.find_one({'task_id': task_id})
    if not task:
        raise HTTPException(status_code=404, detail="Task not found")
    
    if product_index < 0 or product_index >= len(task['products']):
        raise HTTPException(status_code=400, detail="Invalid product index")
    
    # Update product status
    task['products'][product_index]['status'] = data.status
    task['products'][product_index]['completed_by'] = data.completed_by if data.status == 'completed' else None
    
    await db.tasks.update_one(
        {'task_id': task_id},
        {'$set': {'products': task['products']}}
    )
    
    return {'message': 'Product status updated successfully'}

@api_router.get("/photos", response_model=List[Photo])
async def get_all_photos(current_user: dict = Depends(get_current_user)):
    photos = await db.photos.find({}, {'_id': 0}).sort('sku', 1).to_list(10000)
    return [Photo(**photo) for photo in photos]

@api_router.get("/photos/{sku}")
async def get_photo(sku: str, current_user: dict = Depends(get_current_user)):
    photo = await db.photos.find_one({'sku': sku}, {'_id': 0})
    if not photo:
        return {'sku': sku, 'photo_path': None}
    return photo

# Include the router in the main app
app.include_router(api_router)

# Mount static files for photos
app.mount("/uploads", StaticFiles(directory=str(UPLOADS_DIR)), name="uploads")

app.add_middleware(
    CORSMiddleware,
    allow_credentials=True,
    allow_origins=os.environ.get('CORS_ORIGINS', '*').split(','),
    allow_methods=["*"],
    allow_headers=["*"],
)

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

@app.on_event("startup")
async def startup_event():
    await init_admin()
    logger.info('TiPack server started')

@app.on_event("shutdown")
async def shutdown_db_client():
    client.close()
