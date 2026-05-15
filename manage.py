#!/usr/bin/env python
"""Django's command-line utility for administrative tasks."""
import os
import sys


def main():
    """Run administrative tasks."""
    # Add the backend directory to sys.path so apps can be imported
    sys.path.append(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'backend'))
    
    os.environ.setdefault('DJANGO_SETTINGS_MODULE', 'vendor_system.settings')
    try:
        from django.core.management import execute_from_command_line
    except ImportError as exc:
        raise ImportError(
            "Couldn't import Django. Are you sure it's installed and "
            "available on your PYTHONPATH environment variable? Did you "
            "forget to activate a virtual environment?"
        ) from exc

    # If running the development server, also launch a simple static
    # frontend server to serve the `frontend/` folder on port 3000.
    # Only start the frontend server in the autoreload child process to
    # avoid launching it twice when Django's reloader is active.
    frontend_process = None
    if len(sys.argv) > 1 and sys.argv[1] == 'runserver' and os.environ.get('RUN_MAIN') == 'true':
        try:
            import subprocess
            import atexit

            project_root = os.path.dirname(os.path.abspath(__file__))
            frontend_dir = os.path.join(project_root, 'frontend')
            # Start a lightweight static file server for the frontend on port 3000
            frontend_process = subprocess.Popen([
                sys.executable, '-m', 'http.server', '3000', '--directory', frontend_dir
            ], stdout=subprocess.DEVNULL, stderr=subprocess.STDOUT)

            def _cleanup():
                try:
                    if frontend_process and frontend_process.poll() is None:
                        frontend_process.terminate()
                except Exception:
                    pass

            atexit.register(_cleanup)
            print('Started frontend static server at http://localhost:3000')
        except Exception as e:
            print('Could not start frontend server:', e)

    try:
        execute_from_command_line(sys.argv)
    finally:
        # Ensure frontend process is terminated when Django exits
        try:
            if frontend_process and frontend_process.poll() is None:
                frontend_process.terminate()
        except Exception:
            pass


if __name__ == '__main__':
    main()
