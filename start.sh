#!/bin/bash
# GEMBA Walk AI Agent - Startup Script
# ─────────────────────────────────────────────────────────
# BEFORE RUNNING:
#   1. Add your Gemini API key to backend/.env
#      GEMINI_API_KEY=your_actual_key_here
#
#   2. Run this script:
#      chmod +x start.sh && ./start.sh
# ─────────────────────────────────────────────────────────

echo ""
echo "╔══════════════════════════════════════════════╗"
echo "║       GEMBA Walk AI Agent - Starting         ║"
echo "╚══════════════════════════════════════════════╝"
echo ""

# Check API key
if grep -q "your_gemini_api_key_here" backend/.env; then
  echo "⚠  WARNING: Gemini API key not set in backend/.env"
  echo "   Edit backend/.env and add: GEMINI_API_KEY=your_actual_key"
  echo ""
fi

# Start Flask backend in background
echo "▶ Starting backend (Flask) on http://localhost:8000 ..."
cd backend
python app.py &
BACKEND_PID=$!
cd ..

sleep 2

# Serve frontend build
echo "▶ Starting frontend on http://localhost:3000 ..."
cd frontend
npx serve dist -p 3000 &
FRONTEND_PID=$!
cd ..

echo ""
echo "✅ App running at: http://localhost:3000"
echo "   Backend API at: http://localhost:8000"
echo ""
echo "Press Ctrl+C to stop both servers."
echo ""

# Wait and cleanup on exit
trap "kill $BACKEND_PID $FRONTEND_PID 2>/dev/null; echo 'Stopped.'" EXIT
wait