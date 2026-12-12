# RMS_app/decorators.py
from django.shortcuts import redirect, render
from django.urls import resolve, Resolver404
from django.contrib import messages
from functools import wraps

# =========================================================
# DECORATOR: custom_login_required
# =========================================================
# Ensures that the user is logged in (session contains 'user_id').
# If not logged in, redirect to the login page with proper session cleanup.
def custom_login_required(view_func):
    def wrapper(request, *args, **kwargs):
        if "user_id" not in request.session:
            # Clear any residual session data
            request.session.flush()
            messages.info(request, "Your session has expired. Please login again.")
            return redirect('/')  # Not logged in, redirect to login
        return view_func(request, *args, **kwargs)  # User logged in, continue
    return wrapper

# =========================================================
# DECORATOR: logged_in
# =========================================================
# Ensures that logged-in users cannot access certain pages (like login page).
# If the user is already logged in, redirect to the homepage (index).
def logged_in(view_func):
    def wrapper(request, *args, **kwargs):
        user_id = request.session.get("user_id")
        if user_id:
            return redirect('index')  # Already logged in, go to dashboard
        return view_func(request, *args, **kwargs)  # Not logged in, continue
    return wrapper

# =========================================================
# DECORATOR: check_session
# =========================================================
# Validates complete session data and populates request attributes
def check_session(view_func):
    @wraps(view_func)
    def _wrapped_view(request, *args, **kwargs):
        # Check if user_data exists in session
        if 'user_data' not in request.session or 'user_id' not in request.session:
            # Clear any residual session data
            request.session.flush()
            messages.warning(request, "Your session has expired. Please login again.")
            return redirect('/')
        
        try:
            # Populate request attributes from session
            request.user = request.session.get('user_data')[1]
            request.login_id = request.session.get('user_data')[0]
            request.user_type = request.session.get('user_data')[2]
            request.client_name = request.session.get('user_data')[3]
            request.designation = request.session.get('user_data')[4]
            request.ctmid = request.session.get('user_data')[5]
            request.h1_name = request.session.get('user_data')[6]
            request.h2_name = request.session.get('user_data')[7]
            request.id_definition = request.session.get('user_data')[8]
            request.email_id = request.session.get('user_data')[9]
            
            # Optional: Email validation check
            # if request.user_type != "Superadmin":
            #     if not request.email_id:
            #         request.session.flush()
            #         messages.info(request, "Please Update Your E-Mail ID...")
            #         return redirect('login')
            
        except (IndexError, TypeError, KeyError) as e:
            # If session data is corrupted, flush and redirect
            request.session.flush()
            messages.error(request, "Session data corrupted. Please login again.")
            return redirect('/')
        
        return view_func(request, *args, **kwargs)
    return _wrapped_view

# =========================================================
# MIDDLEWARE: RedirectToIndexMiddleware
# =========================================================
# Handles invalid URLs (Resolver404) and redirects them to the homepage.
class RedirectToIndexMiddleware:
    def __init__(self, get_response):
        self.get_response = get_response
    
    def __call__(self, request):
        try:
            resolve(request.path)  # Try to resolve the requested URL
        except Resolver404:
            # Check if user is logged in
            if 'user_id' in request.session:
                return redirect('/index/')  # Valid user, redirect to dashboard
            else:
                return redirect('/')  # Not logged in, redirect to login
        
        return self.get_response(request)  # Valid URL, continue request

# =========================================================
# DECORATOR: logout_view (Updated)
# =========================================================
def logout_view(request):
    """Properly logout user by clearing session"""
    request.session.flush()
    messages.success(request, "You have been logged out successfully.")
    return redirect('/')