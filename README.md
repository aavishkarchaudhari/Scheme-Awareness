# EduScholar

**A comprehensive scholarship discovery and matching platform for students across India.**

## Overview

EduScholar helps students find scholarships that match their profile. The platform features an intelligent matching algorithm, comprehensive database of 400+ scholarships, and user-friendly interface for filtering and applying.

## Key Features

- **Smart Profile Matching** - Fill your profile and get personalized scholarship recommendations
- **Scholarship Database** - 400+ government and private scholarships (all levels: School, UG, PG, PhD)
- **Filtering & Search** - Filter by level, course, amount, or eligibility criteria
- **Favorites** - Save scholarships for later with persistent storage
- **Scholarship Comparison** - Compare up to 3 scholarships side-by-side
- **PDF Export** - Download personalized scholarship reports
- **Local Profile Storage** - Automatically save your profile information

## Technology Stack

- **Frontend:** HTML5, CSS3, JavaScript (ES6+)
- **Styling:** Tailwind CSS + Custom CSS
- **Data:** JSON (scholarships.json)
- **Storage:** Browser LocalStorage
- **Browsers:** Chrome 90+, Firefox 88+, Safari 14+, Edge 90+

## Project Structure

```
EduScholar/
├── index.html           # Landing page
├── form.html            # Student profile form
├── dashboard.html       # Results dashboard
├── app.js               # Main JavaScript logic
├── styles.css           # Custom styles
├── scholarships.json    # Scholarship database
├── news.html            # News section
├── results.html         # Detailed results view
└── README.md            # This file
```

## How to Use

1. Open `index.html` in your browser
2. Click "Start Your Scholarship Journey"
3. Fill out your profile (name, age, education level, course, income, category, etc.)
4. View matched scholarships - eligible ones highlighted in green
5. Filter, search, compare, and save scholarships
6. Export results as PDF

## Profile Fields

**Required:** Name, Age, Education Level, Course, Annual Family Income  
**Optional:** Email, GPA, Percentage, Caste Category, Gender, PWD Status

## Eligibility Matching

The algorithm matches based on:
- Educational level
- Course/Stream
- Academic performance (GPA/percentage)
- Income criteria
- Category (SC/ST/OBC)
- Gender
- Disability status

## Notes

- Built for Smart India Hackathon 2025
- Client-side processing - no backend required
- Responsive design works on desktop, tablet, and mobile
- All data stored locally in browser