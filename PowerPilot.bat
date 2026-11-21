@echo off
rem Starts PowerPilot (asks for admin rights - needed for Acer modes/fans and NVIDIA clock control)
start "" pythonw "%~dp0powerpilot.py"
