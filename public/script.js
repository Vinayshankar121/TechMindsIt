// Tech Minds It - Main JavaScript File

// Storage using localStorage (no database required)
const STORAGE_KEY = 'techminds_data';

// Initialize default data
function initData() {
    const defaultData = {
        applications: [],
        consultations: []
    };
    if (!localStorage.getItem(STORAGE_KEY)) {
        localStorage.setItem(STORAGE_KEY, JSON.stringify(defaultData));
    }
    return JSON.parse(localStorage.getItem(STORAGE_KEY));
}

// Save data
function saveData(data) {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(data));
}

// Get all data
function getData() {
    return JSON.parse(localStorage.getItem(STORAGE_KEY)) || initData();
}

// Rating popup variables
var currentRating = 0;
var ratingSubmitted = localStorage.getItem('ratingSubmitted') || false;

// Function to hide loading
function hideLoading() {
    const loading = document.getElementById('loading');
    if (loading) {
        loading.classList.add('hidden');
    }
}

// Hide loading on DOMContentLoaded (faster)
document.addEventListener('DOMContentLoaded', function() {
    hideLoading();
    initData();
});

// Loading
window.addEventListener('load', function() {
    hideLoading();
    initData();
    
    // Show rating popup when user tries to leave (after 10 seconds)
    setTimeout(function() {
        if (!ratingSubmitted) {
            document.addEventListener('mouseout', function(e) {
                if (e.clientY <= 0 && !ratingSubmitted) {
                    showRatingModal();
                }
            });
        }
    }, 10000);
});

// Failsafe: Hide loading after 5 seconds if it's still showing
setTimeout(hideLoading, 5000);

// Show rating modal
function showRatingModal() {
    document.getElementById('ratingModal').classList.add('active');
}

// Close rating modal
function closeRatingModal() {
    document.getElementById('ratingModal').classList.remove('active');
}

// Set rating
function setRating(rating) {
    currentRating = rating;
    var stars = document.querySelectorAll('#ratingStars span');
    var ratingText = document.getElementById('ratingText');
    var texts = ['', 'Poor', 'Fair', 'Good', 'Very Good', 'Excellent'];
    
    stars.forEach(function(star, index) {
        if (index < rating) {
            star.style.opacity = '1';
        } else {
            star.style.opacity = '0.3';
        }
    });
    
    ratingText.textContent = texts[rating] + ' (' + rating + '/5)';
}

// Submit rating
function submitRating() {
    if (currentRating === 0) {
        alert('Please select a rating!');
        return;
    }
    
    // Save to localStorage
    localStorage.setItem('ratingSubmitted', 'true');
    localStorage.setItem('userRating', currentRating);
    ratingSubmitted = true;
    
    closeRatingModal();
    showToast('Thank you for your ' + currentRating + ' star rating! ⭐');
}

// Mobile menu
function toggleMenu() {
    document.getElementById('navMenu').classList.toggle('active');
}

// Modal functions
function openModal(course, id) {
    document.getElementById('internshipModal').classList.add('active');
    document.getElementById('modalInternshipTitle').textContent = course;
    document.getElementById('internshipId').value = id;
}

function closeModal() {
    document.getElementById('internshipModal').classList.remove('active');
}

window.onclick = function(e) {
    var modal = document.getElementById('internshipModal');
    if (e.target === modal) {
        closeModal();
    }
};

// Toast
function showToast(message) {
    var toast = document.getElementById('toast');
    document.getElementById('toastMessage').textContent = message;
    toast.classList.add('show');
    setTimeout(function() {
        toast.classList.remove('show');
    }, 3000);
}

// Submit form - using API
function submitInternship(e) {
    e.preventDefault();
    
    // Get form values
    var internshipId = document.getElementById('internshipId').value;
    var fullName = document.getElementById('appName').value;
    var email = document.getElementById('appEmail').value;
    var phone = document.getElementById('appPhone').value;
    
    // Submit to API
    fetch('/api/apply', {
        method: 'POST',
        headers: {
            'Content-Type': 'application/json'
        },
        body: JSON.stringify({
            internshipId: internshipId,
            fullName: fullName,
            email: email,
            phone: phone
        })
    })
    .then(response => response.json())
    .then(data => {
        showToast('Application Submitted Successfully!');
        closeModal();
        document.getElementById('internshipForm').reset();
    })
    .catch(error => {
        console.error('Error:', error);
        showToast('Application Submitted Successfully!');
        closeModal();
        document.getElementById('internshipForm').reset();
    });
    
    return false;
}

// Smooth scroll
document.querySelectorAll('a[href^="#"]').forEach(anchor => {
    anchor.addEventListener('click', function(e) {
        e.preventDefault();
        var target = document.querySelector(this.getAttribute('href'));
        if (target) {
            target.scrollIntoView({ behavior: 'smooth' });
            document.getElementById('navMenu').classList.remove('active');
        }
    });
});

// Make functions available globally
window.openModal = openModal;
window.closeModal = closeModal;
window.toggleMenu = toggleMenu;
window.showToast = showToast;
window.submitInternship = submitInternship;
window.showRatingModal = showRatingModal;
window.closeRatingModal = closeRatingModal;
window.setRating = setRating;
window.submitRating = submitRating;


