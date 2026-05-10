"""
Word AI Agent - Backend Server
Handles AI API calls and document manipulation via python-docx
"""

from flask import Flask, request, jsonify
from flask_cors import CORS
import os
import tempfile
import base64
import json
import traceback

from agent import WordAIAgent
from config import Config

app = Flask(__name__)
CORS(app, origins="*")  # Allow Office Add-in to connect

# Initialize agent
agent = WordAIAgent()


@app.route("/api/health", methods=["GET"])
def health():
    return jsonify({"status": "ok", "message": "Word AI Agent is running"})


@app.route("/api/config", methods=["GET", "POST"])
def config_endpoint():
    """Get or set API configuration"""
    if request.method == "GET":
        cfg = Config.load()
        # Don't expose the full API key
        safe_cfg = {
            "provider": cfg.get("provider", ""),
            "model": cfg.get("model", ""),
            "api_key_set": bool(cfg.get("api_key", "")),
            "base_url": cfg.get("base_url", ""),
        }
        return jsonify(safe_cfg)

    data = request.json
    Config.save(data)
    return jsonify({"success": True, "message": "Configuration saved"})


@app.route("/api/chat", methods=["POST"])
def chat():
    """
    Main chat endpoint.
    Receives the document content + user message,
    returns AI response + optional document operations.
    """
    try:
        data = request.json
        user_message = data.get("message", "")
        doc_content = data.get("doc_content", "")
        conversation_history = data.get("history", [])
        selected_text = data.get("selected_text", "")

        if not user_message:
            return jsonify({"error": "No message provided"}), 400

        response = agent.chat(
            user_message=user_message,
            doc_content=doc_content,
            conversation_history=conversation_history,
            selected_text=selected_text,
        )
        return jsonify(response)

    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


@app.route("/api/apply-operation", methods=["POST"])
def apply_operation():
    """
    Apply a document operation (insert, replace, format, etc.)
    Receives base64-encoded docx, operation details
    Returns modified base64-encoded docx
    """
    try:
        data = request.json
        doc_b64 = data.get("doc_base64", "")
        operation = data.get("operation", {})

        if not doc_b64:
            return jsonify({"error": "No document provided"}), 400

        # Decode document
        doc_bytes = base64.b64decode(doc_b64)

        # Apply operation
        from doc_operations import apply_operation as apply_op
        result_bytes = apply_op(doc_bytes, operation)

        # Return modified document
        result_b64 = base64.b64encode(result_bytes).decode("utf-8")
        return jsonify({"doc_base64": result_b64, "success": True})

    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


@app.route("/api/analyze", methods=["POST"])
def analyze_document():
    """Analyze document and return structured info"""
    try:
        data = request.json
        doc_b64 = data.get("doc_base64", "")

        if not doc_b64:
            return jsonify({"error": "No document provided"}), 400

        doc_bytes = base64.b64decode(doc_b64)

        from doc_operations import analyze_document as analyze_doc
        analysis = analyze_doc(doc_bytes)
        return jsonify(analysis)

    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


if __name__ == "__main__":
    print("=" * 50)
    print("  Word AI Agent Backend Server")
    print("  Running at http://localhost:5000")
    print("=" * 50)
    app.run(debug=True, port=5000, host="localhost")
