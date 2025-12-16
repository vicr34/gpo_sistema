import os
import sys
import subprocess

def run_streamlist ():
    script_path = os.path.join(os.path.dirname(__file__), "app.py")
    
    subprocess.run(["streamlist", " run ", script_path])


if __name__ == "__main__":
    run_streamlist()