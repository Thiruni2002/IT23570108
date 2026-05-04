@echo off
python IT23570108_test_automation.py --excel "IT23570108_Assignment 1 - Test cases.xlsx" --url "https://www.pixelssuite.com/chat-translator" --wait-ms 8000 --retry-wait-ms 2000 --retries 15 --type-delay-ms 100 --slow-mo-ms 300 --save-every 1
pause
