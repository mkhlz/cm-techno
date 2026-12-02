# CM Techno Solution

Official web application for **CM Techno Solution**, an IT training institute and digital marketing agency based in Malad West, Mumbai. Built as a single-page application using React, Vite, and Tailwind CSS.

## Overview

The site showcases CM Techno Solution's training programs, digital marketing agency services, franchise opportunities, and student/client enquiry workflows.

### Pages & Routes

| Route | Component | Purpose |
| :--- | :--- | :--- |
| `/` | `HomePage` | Overview of training programs, agency services, and testimonials |
| `/it-courses` | `ITCoursesPage` | Filterable catalog of 18 IT, finance, design, and academic courses |
| `/courses/:slug` | `CourseDetailsTemplate` | Detailed syllabus, duration, and overview for each course |
| `/digital-marketing-services` | `DigitalMarketingServicesPage` | Performance marketing, SEO, web development, and lead generation services |
| `/franchise` | `FranchisePage` | Education franchise partnership overview and enquiry |
| `/why-choose-us` | `WhyChooseUsPage` | Key differentiators for students and business clients |
| `/contact` | `ContactPage` | Location map, contact details, and Formspree enquiry form |

Additional UI features include a responsive navigation header and footer, course cards, an auto-opening enquiry modal (`EnquiryFormModal`), toast notifications, and a floating WhatsApp chat link.

## Tech Stack

- **Framework:** React 18 (`react`, `react-dom`), React Router v7 (`react-router-dom`)
- **Build Tool:** Vite 4 (`vite`, `@vitejs/plugin-react`)
- **Styling & UI:** Tailwind CSS 3, Radix UI primitives, `framer-motion`, `lucide-react`, `react-icons`
- **SEO & Metadata:** `react-helmet` and `tools/generate-llms.js` (generates `public/llms.txt`)
- **Runtime:** Node.js `20.19.1` (specified in `.nvmrc`)

## Project Structure

```text
.
├── index.html                  # HTML entry point
├── package.json                # Dependencies and npm scripts
├── vite.config.js              # Vite configuration and custom dev plugins
├── tailwind.config.js          # Tailwind CSS configuration
├── postcss.config.js           # PostCSS configuration
├── eslint.config.mjs           # ESLint configuration
├── .nvmrc                      # Pinned Node.js version (20.19.1)
├── plugins/                    # Custom Vite plugins (selection mode, visual editor, iframe route restoration)
├── public/
│   ├── .htaccess               # Apache rewrite and asset caching rules for SPA hosting
│   ├── llms.txt                # Generated page index
│   └── assets/                 # Logos and favicon
├── src/
│   ├── App.jsx                 # App routes, layout, enquiry modal, and WhatsApp button
│   ├── main.jsx                # React root mount
│   ├── index.css               # Global styles and Tailwind directives
│   ├── components/             # Header, Footer, modals, CourseCard, and ui/ primitives
│   ├── data/courses.js         # Course catalog definitions (18 courses)
│   ├── lib/utils.js            # Classname and UI utility helpers
│   └── pages/                  # Route page components
└── tools/
    └── generate-llms.js        # Generates public/llms.txt during build
```

## Getting Started

### Prerequisites

- Node.js `20.19.1` (matching `.nvmrc`)
- npm

### Installation & Development

```bash
npm install
npm run dev
```

The development server runs on port `3000` (`vite --host :: --port 3000`).

### Available Scripts

| Script | Description |
| :--- | :--- |
| `npm run dev` | Start the Vite development server on port 3000 |
| `npm run build` | Generate `public/llms.txt` and build the production bundle with Vite |
| `npm run preview` | Preview the production build locally on port 3000 |
| `npm run lint` | Run ESLint quietly across the repository |
| `npm run lint:warn` | Run ESLint with warnings displayed |

## Deployment

The `public/.htaccess` file configures Apache `mod_rewrite` to serve `index.html` for client-side routes and sets `Cache-Control` headers for static assets under `/assets/`. Build output can be generated with `npm run build` and deployed to any static host supporting SPAs.
