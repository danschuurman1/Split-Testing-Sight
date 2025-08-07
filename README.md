# Split-Testing-Site
# Instagram Split-Testing Tracker

A comprehensive web application for tracking and analyzing Instagram account performance across different growth strategies. This tool allows you to monitor multiple accounts, compare strategies, and track daily engagement metrics.

## 🚀 Features

### 1. **Analyze Page**
- Compare performance by strategy or individual accounts
- View average metrics (follows, likes, comments, time on app)
- Interactive charts showing trends over time
- Detailed daily breakdown tables
- Support for comparing multiple strategies/accounts simultaneously

### 2. **Input Page**
- Real-time activity tracking for each account
- Increment/decrement counters for follows, likes, and comments
- Built-in timer for tracking time spent on app
- Quick account switching with previous/next buttons
- Automatic calculation of account age and current day

### 3. **Data Tab**
- View complete dataset in a scrollable table
- Export all data to CSV format
- Real-time data synchronization

### 4. **Add Account Tab**
- Easy form to add new Instagram accounts
- Configure proxy settings per account
- Set strategy and start date for each account

## 📁 Project Structure

```
instagram-split-testing-tracker/
├── backend/
│   ├── app.py                 # FastAPI application
│   └── requirements.txt        # Python dependencies
├── frontend/
│   └── index.html             # Complete frontend application
├── data/
│   └── Split_Testing_Tracker.xlsx  # Excel database (auto-created)
└── README.md
```

## 🛠️ Installation & Setup

### Prerequisites
- Python 3.8+
- Node.js (optional, for local development)
- Git

### Backend Setup

1. **Clone the repository:**
```bash
git clone https://github.com/yourusername/instagram-split-testing-tracker.git
cd instagram-split-testing-tracker
```

2. **Create a virtual environment:**
```bash
python -m venv venv
source venv/bin/activate  # On Windows: venv\Scripts\activate
```

3. **Install dependencies:**
```bash
pip install -r backend/requirements.txt
```

4. **Run the backend server:**
```bash
cd backend
python app.py
```

The API will be available at `http://localhost:8000`

### Frontend Setup

1. **For local development:**
   - Open `frontend/index.html` in your browser
   - Update the `API_URL` variable in the script to point to your backend:
   ```javascript
   const API_URL = 'http://localhost:8000/api';
   ```

2. **For production:**
   - Update `API_URL` to your deployed backend URL
   - Deploy the HTML file to GitHub Pages or any static hosting service

## 🚀 Deployment

### Backend Deployment Options

#### Option 1: Deploy to Render.com

1. Create a new Web Service on Render
2. Connect your GitHub repository
3. Configure:
   - **Build Command:** `pip install -r requirements.txt`
   - **Start Command:** `uvicorn app:app --host 0.0.0.0 --port $PORT`
   - **Environment:** Python 3

#### Option 2: Deploy to Railway.app

1. Install Railway CLI: `npm i -g @railway/cli`
2. Login: `railway login`
3. Initialize: `railway init`
4. Deploy: `railway up`

#### Option 3: Deploy to Vercel

1. Create `vercel.json` in backend folder:
```json
{
  "builds": [
    {
      "src": "app.py",
      "use": "@vercel/python"
    }
  ],
  "routes": [
    {
      "src": "/(.*)",
      "dest": "app.py"
    }
  ]
}
```

2. Deploy: `vercel --prod`

### Frontend Deployment to GitHub Pages

1. **Create a new repository** on GitHub

2. **Push your code:**
```bash
git init
git add .
git commit -m "Initial commit"
git remote add origin https://github.com/yourusername/your-repo.git
git push -u origin main
```

3. **Enable GitHub Pages:**
   - Go to Settings → Pages
   - Source: Deploy from a branch
   - Branch: main, folder: /frontend
   - Save

4. **Update API URL** in index.html:
```javascript
const API_URL = 'https://your-backend-url.com/api';
```

Your site will be available at: `https://yourusername.github.io/your-repo/`

## 📊 Excel Data Structure

The application uses an Excel file as its database with the following structure:

### Row Labels (Column A)
- Row 1-8: Account metadata (User ID, Password, Strategy, etc.)
- Row 9+: Daily activity data (6 rows per day × 100 days)

### Account Columns (B+)
Each column represents one Instagram account with all its data.

### Daily Data Structure (per day)
- Follows count
- Likes count  
- Comments count
- Total Actions (calculated)
- Time on App (minutes)
- Account Status

## 🔧 Configuration

### CORS Settings
Update CORS origins in `app.py` for production:
```python
app.add_middleware(
    CORSMiddleware,
    allow_origins=["https://yourusername.github.io"],
    # ... other settings
)
```

### API Endpoints

- `GET /api/accounts` - List all accounts
- `GET /api/strategies` - List all unique strategies
- `GET /api/user_data/{user_id}` - Get specific account data
- `POST /api/update_user_data` - Update account activity
- `GET /api/strategy_data/{strategy}` - Get aggregated strategy data
- `GET /api/all_data` - Get complete dataset
- `POST /api/add_account` - Add new account
- `GET /api/export_csv` - Export data as CSV

## 📱 Usage Guide

### Adding a New Account
1. Navigate to "Add Account" tab
2. Fill in account details (User ID, Password, Strategy)
3. Set the start date and proxy information
4. Click "Add Account"

### Tracking Daily Activity
1. Go to "Input" tab
2. Select an account from dropdown
3. Use +/- buttons to track actions
4. Use timer to track time spent
5. Click "Update Account" to save

### Analyzing Performance
1. Open "Analyze" tab
2. Choose comparison mode (Strategy or Account)
3. Select items to compare
4. Click "Analyze" to see results and charts

### Exporting Data
1. Go to "Data" tab
2. Click "Download CSV" button
3. File will download automatically

## 🔐 Security Considerations

- Store sensitive data (passwords, proxy credentials) securely
- Use environment variables for production API keys
- Implement authentication for production use
- Consider encrypting the Excel file
- Use HTTPS for all production deployments

## 🐛 Troubleshooting

### Common Issues

1. **CORS Error:**
   - Ensure backend CORS settings include your frontend URL
   - Check that API_URL in frontend matches backend URL

2. **Excel File Not Found:**
   - The app auto-creates the Excel file on first run
   - Ensure the `data/` directory exists

3. **Can't Connect to Backend:**
   - Verify backend is running
   - Check firewall settings
   - Ensure correct port configuration

## 📈 Future Enhancements

- [ ] User authentication and multi-user support
- [ ] Advanced filtering and search capabilities  
- [ ] Automated data import from Instagram API
- [ ] Email notifications for account status changes
- [ ] Mobile app version
- [ ] Data backup and restore functionality
- [ ] Advanced analytics and ML predictions
- [ ] Bulk operations for multiple accounts

## 🤝 Contributing

1. Fork the repository
2. Create a feature branch: `git checkout -b feature/amazing-feature`
3. Commit changes: `git commit -m 'Add amazing feature'`
4. Push to branch: `git push origin feature/amazing-feature`
5. Open a Pull Request

## 📄 License

This project is licensed under the MIT License - see the LICENSE file for details.

## 👥 Support

For issues, questions, or suggestions:
- Open an issue on GitHub
- Contact: your-email@example.com

## 🙏 Acknowledgments

- Built with FastAPI and Tailwind CSS
- Charts powered by Chart.js
- Excel handling via openpyxl

---

**Note:** This tool is for educational and analysis purposes. Ensure compliance with Instagram's Terms of Service when using automation tools.
