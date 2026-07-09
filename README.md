# Fact Teller Agent API

A Python backend featuring an AI-powered Fact Teller Agent using **Azure OpenAI (GPT-4o)** and built on top of **aiohttp**. It serves as an asynchronous web server that accepts inputs, greetings, and conversations, responding with fascinating, creative facts.

## Setup Instructions

### 1. Prerequisites
Make sure you have Python 3.12+ installed on your system.

### 2. Install Dependencies
Install the required packages using pip:
```bash
pip install -r requirements.txt
```

### 3. Configuration
1. Open the `.env` file in the root folder:
   - Replace `<your-api-key>` with your actual Azure OpenAI subscription key.
   - Adjust the `AZURE_OPENAI_ENDPOINT`, `AZURE_OPENAI_DEPLOYMENT_NAME`, or `PORT` if needed.

### 4. Running the Web Server
Start the web server by running:
```bash
python app.py
```

By default, the server will run on `http://localhost:8080`.

---

## API Endpoints and Testing

### 1. Root Endpoint (`GET /`)
Check documentation and instructions.
```bash
curl http://localhost:8080/
```

### 2. Health & Config Status (`GET /health`)
Verify configuration and system health status.
```bash
curl http://localhost:8080/health
```

### 3. Chat / Ask Agent (`POST /api/chat`)
Sends a query to the creative Fact Teller Agent.

#### Test Greeting / Natural Conversation:
```bash
curl -X POST http://localhost:8080/api/chat \
  -H "Content-Type: application/json" \
  -d '{"message": "Hello there! Introduce yourself."}'
```

#### Test Fact Requests:
```bash
curl -X POST http://localhost:8080/api/chat \
  -H "Content-Type: application/json" \
  -d '{"topic": "Paris"}'
```
or:
```bash
curl -X POST http://localhost:8080/api/chat \
  -H "Content-Type: application/json" \
  -d '{"prompt": "Quantum Computing"}'
```
