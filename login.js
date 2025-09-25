document.addEventListener('DOMContentLoaded', function() {
    const loginForm = document.getElementById('login-form');
    const togglePassword = document.querySelector('.toggle-password');
    const passwordInput = document.getElementById('password');
    const loginStatus = document.getElementById('login-status');
  
    // Toggle password visibility
    togglePassword.addEventListener('click', function() {
      const type = passwordInput.getAttribute('type') === 'password' ? 'text' : 'password';
      passwordInput.setAttribute('type', type);
      this.querySelector('i').classList.toggle('fa-eye-slash');
    });
  
    // Form submission
    loginForm.addEventListener('submit', function(e) {
      e.preventDefault();
      
      const email = document.getElementById('email').value;
      const password = passwordInput.value;
      const rememberMe = document.querySelector('input[name="remember"]').checked;
  
      // Simple validation
      if (!email || !password) {
        showLoginStatus('Please fill in all fields', 'error');
        return;
      }
  
      // Show loading state
      const submitBtn = loginForm.querySelector('button[type="submit"]');
      const originalText = submitBtn.innerHTML;
      submitBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Authenticating...';
      submitBtn.disabled = true;

      // Make API call to login endpoint
      fetch('https://department-mangement-system-97wj.onrender.com/api/auth/login', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          email: email,
          password: password
        })
      })
      .then(response => response.json())
      .then(data => {
        console.log('Login response:', data); // For debugging

        if (data.token) {
          // Successful login
          if (rememberMe) {
            localStorage.setItem('rememberedEmail', email);
          }
          
          // Store token
          localStorage.setItem('token', data.token); // Changed from 'authToken' to 'token' to match other code
          
          // Store user data if available
          if (data.user) {
            localStorage.setItem('userData', JSON.stringify(data.user));
          }
          
          // Check role - handle various possible response structures
          const role = data.role || (data.user && data.user.role);
          
          // For debugging
          console.log('Detected role:', role);
          
          // Check if user is an admin (case-insensitive)
          if (role && role.toLowerCase() === 'admin') {
            window.location.href = 'admin.html';
          } else {
            showLoginStatus('Access denied. Admin privileges required.', 'error');
            submitBtn.innerHTML = originalText;
            submitBtn.disabled = false;
          }
        } else {
          // Failed login
          showLoginStatus(data.message || 'Invalid credentials. Please try again.', 'error');
          submitBtn.innerHTML = originalText;
          submitBtn.disabled = false;
        }
      })
      .catch(error => {
        console.error('Login error:', error);
        showLoginStatus('An error occurred. Please try again later.', 'error');
        submitBtn.innerHTML = originalText;
        submitBtn.disabled = false;
      });
    });
  
    // Show login status messages
    function showLoginStatus(message, type) {
      loginStatus.textContent = message;
      loginStatus.className = 'login-status ' + type;
      loginStatus.classList.add('show');
      
      setTimeout(() => {
        loginStatus.classList.remove('show');
      }, 5000);
    }
  
    // Check for remembered email
    const rememberedEmail = localStorage.getItem('rememberedEmail');
    if (rememberedEmail) {
      document.getElementById('email').value = rememberedEmail;
      document.querySelector('input[name="remember"]').checked = true;
    }
  });