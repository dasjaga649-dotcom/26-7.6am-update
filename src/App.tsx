import React, { useState, useEffect, useRef } from 'react';

// Add Web Speech API type declarations
declare global {
  interface Window {
    SpeechRecognition: typeof SpeechRecognition;
    webkitSpeechRecognition: typeof SpeechRecognition;
  }
}
import { marked } from 'marked';
import jsPDF from 'jspdf';
import html2canvas from 'html2canvas';
import { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType } from 'docx';
import './App.css';
import './search-animations.css';

// Configure marked for better HTML and markdown handling
marked.setOptions({
  async: false,
  breaks: true, // Enable line breaks
  gfm: true, // Enable GitHub flavored markdown
  pedantic: false, // Don't conform to original markdown.pl
});

// HTML escape function for safe rendering
const escapeHtml = (text: string): string => {
  if (typeof text !== 'string') return '';
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#x27;');
};

// Configure renderer for better handling of specific elements
const renderer = new marked.Renderer();

// Improve code block rendering
renderer.code = function({ text, lang, escaped }: { text: string; lang?: string; escaped?: boolean }) {
  const validLanguage = lang && lang.match(/^[a-zA-Z0-9-_]+$/);
  const langClass = validLanguage ? `language-${lang}` : '';
  return `<pre><code class="hljs ${langClass}">${escaped ? text : escapeHtml(text)}</code></pre>`;
};

// Improve link rendering with proper security
renderer.link = function({ href, title, tokens }: { href: string; title?: string | null; tokens: any[] }) {
  // Safely handle href - ensure it's a string before processing
  let cleanHref = '#'; // Default fallback
  if (href && typeof href === 'string') {
    cleanHref = href.replace(/javascript:/gi, '');
  }

  // Extract text from tokens
  const text = tokens.map((token: any) => token.raw || token.text || '').join('');

  const titleAttr = title ? ` title="${escapeHtml(title)}"` : '';
  const target = cleanHref.startsWith('http') ? ' target="_blank" rel="noopener noreferrer"' : '';
  return `<a href="${escapeHtml(cleanHref)}"${titleAttr}${target}>${text}</a>`;
};

// Set the custom renderer
marked.setOptions({ renderer });

interface Message {
  id: number;
  text: string;
  isUser: boolean;
  timestamp: Date;
  response?: BotResponse;
  query?: string; // Store the original user question for bot messages
}

interface BotResponse {
  answer: string;
  related_content?: RelatedContent[];
  recommendations?: string[];
  file_links?: FileLink[];
  tables?: Table[];
}

interface RelatedContent {
  image?: string;
  title: string;
  url: string;
}

interface FileLink {
  title: string;
  url: string;
}

interface Table {
  title: string;
  headers: string[];
  rows: string[][];
}

interface QuestionCard {
  icon: string;
  title: string;
  description: string;
  category: string;
}

// Robust image component with fallback handling
const ImageWithFallback: React.FC<{
  src?: string;
  alt: string;
  className?: string;
  fallbackSrc: string;
  fallbackAlt: string;
}> = ({ src, alt, className, fallbackSrc, fallbackAlt }) => {
  const [imgSrc, setImgSrc] = useState<string>(src || fallbackSrc);
  const [hasError, setHasError] = useState(false);

  useEffect(() => {
    setImgSrc(src || fallbackSrc);
    setHasError(false);
  }, [src, fallbackSrc]);

  const handleError = () => {
    if (!hasError && imgSrc !== fallbackSrc) {
      setHasError(true);
      setImgSrc(fallbackSrc);
      // Only log if it's not already a fallback and not "No image found"
      if (src && src !== "No image found." && !src.includes('hutech-logo')) {
        console.warn('Image fallback applied for:', src);
      }
    }
  };

  // Don't render anything if no image available
  if (!src || src === "No image found.") {
    return (
      <img
        src={fallbackSrc}
        alt={fallbackAlt}
        className={className}
      />
    );
  }

  return (
    <img
      src={imgSrc}
      alt={hasError ? fallbackAlt : alt}
      className={className}
      onError={handleError}
    />
  );
};

function App() {
  const [messages, setMessages] = useState<Message[]>([
    {
      id: 1,
      text: "Hello! I am your AI partner, Husqy. How can I help you today?",
      isUser: false,
      timestamp: new Date()
    }
  ]);
  const [inputValue, setInputValue] = useState('');

  // Update hasInputText state when inputValue changes
  useEffect(() => {
    setHasInputText(inputValue.trim().length > 0);
  }, [inputValue]);
  const [isLoading, setIsLoading] = useState(false);
  const [currentPage, setCurrentPage] = useState<'client' | 'chat'>('client');
  const [isSearching, setIsSearching] = useState(false);
  const [hasInputText, setHasInputText] = useState(false);
  const [isListening, setIsListening] = useState(false);
  const [showMenu, setShowMenu] = useState(false);
  const recognitionRef = useRef<SpeechRecognition | null>(null);
  const timeoutRef = useRef<NodeJS.Timeout | null>(null);
  const [isTransitioning, setIsTransitioning] = useState(false);
  const [searchInitiated, setSearchInitiated] = useState(false);
  const menuRef = useRef<HTMLDivElement>(null);
  const [scrollTriggered, setScrollTriggered] = useState(false);
  const [activeNavItem, setActiveNavItem] = useState('Home');
  const [showChatContent, setShowChatContent] = useState(false);
  const [chatSearchEntering, setChatSearchEntering] = useState(false);
  const chatHistoryRef = useRef<HTMLDivElement>(null);

  // Auto-scroll to bottom when new messages are added (using page scroll)
  useEffect(() => {
    if (currentPage === 'chat') {
      const scrollToBottom = () => {
        // Always use window scroll since we removed container scrolling
        window.scrollTo({
          top: document.body.scrollHeight,
          behavior: 'smooth'
        });
      };

      // Immediate scroll for instant feedback
      scrollToBottom();

      // Additional delayed scroll to ensure DOM is fully updated
      setTimeout(scrollToBottom, 100);

      // Extra scroll for typewriter effect completion and new thoughts
      setTimeout(scrollToBottom, 500);
      setTimeout(scrollToBottom, 1000); // For longer typewriter content
    }
  }, [messages, currentPage]);

  // Additional auto-scroll for loading state changes
  useEffect(() => {
    if (currentPage === 'chat' && isLoading) {
      const scrollToBottom = () => {
        window.scrollTo({
          top: document.body.scrollHeight,
          behavior: 'smooth'
        });
      };
      setTimeout(scrollToBottom, 100);
    }
  }, [isLoading, currentPage]);

  // Close menu when clicking outside
  useEffect(() => {
    const handleClickOutside = (event: MouseEvent) => {
      if (menuRef.current && !menuRef.current.contains(event.target as Node)) {
        setShowMenu(false);
      }
    };

    if (showMenu) {
      document.addEventListener('mousedown', handleClickOutside);
    }

    return () => {
      document.removeEventListener('mousedown', handleClickOutside);
    };
  }, [showMenu]);

  // Add scroll detection for smooth chat page transition
  useEffect(() => {
    if (currentPage === 'client' && !isTransitioning) {
      const handleScroll = () => {
        const scrollTop = window.pageYOffset || document.documentElement.scrollTop;
        const windowHeight = window.innerHeight;
        const documentHeight = document.documentElement.scrollHeight;

        // Check if scrolled to bottom (with small threshold)
        if (scrollTop + windowHeight >= documentHeight - 50) {
          if (!scrollTriggered) {
            setScrollTriggered(true);
            setCurrentPage('chat');
            setSearchInitiated(true);
          }
        }
      };

      window.addEventListener('scroll', handleScroll, { passive: true });

      return () => {
        window.removeEventListener('scroll', handleScroll);
      };
    }
  }, [currentPage, isTransitioning, scrollTriggered]);

  // Voice recognition functionality
  useEffect(() => {
    // Check if browser supports speech recognition
    const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;
    if (!SpeechRecognition) {
      console.warn('Speech recognition not supported in this browser');
      return;
    }

    const recognition = new SpeechRecognition();
    recognition.continuous = true;
    recognition.interimResults = true;
    recognition.lang = 'en-US';

    recognition.onstart = () => {
      setIsListening(true);
    };

    recognition.onresult = (event) => {
      let transcript = '';
      for (let i = event.resultIndex; i < event.results.length; i++) {
        if (event.results[i].isFinal) {
          transcript += event.results[i][0].transcript;
        }
      }

      if (transcript.trim()) {
        setInputValue(transcript.trim());

        // Clear existing timeout
        if (timeoutRef.current) {
          clearTimeout(timeoutRef.current);
        }

        // Set new timeout for 4 seconds of silence
        timeoutRef.current = setTimeout(() => {
          stopListening();
          if (transcript.trim()) {
            sendMessage(transcript.trim());
          }
        }, 4000);
      }
    };

    recognition.onerror = (event) => {
      console.error('Speech recognition error:', event.error);
      setIsListening(false);
      if (timeoutRef.current) {
        clearTimeout(timeoutRef.current);
      }
    };

    recognition.onend = () => {
      setIsListening(false);
      if (timeoutRef.current) {
        clearTimeout(timeoutRef.current);
      }
    };

    recognitionRef.current = recognition;

    return () => {
      if (recognitionRef.current) {
        recognitionRef.current.stop();
      }
      if (timeoutRef.current) {
        clearTimeout(timeoutRef.current);
      }
    };
  }, []);

  const startListening = () => {
    if (recognitionRef.current && !isListening) {
      setInputValue(''); // Clear any existing text
      recognitionRef.current.start();
    }
  };

  const stopListening = () => {
    if (recognitionRef.current && isListening) {
      recognitionRef.current.stop();
    }
    if (timeoutRef.current) {
      clearTimeout(timeoutRef.current);
    }
  };

  // Mock response function to simulate backend API
  const getMockResponse = (query: string): BotResponse => {
    const lowerQuery = query.toLowerCase();

    // Founder/CEO responses
    if (lowerQuery.includes('founder') || lowerQuery.includes('ceo')) {
      return {
        answer: `## Leadership at Hutech Solutions

**Founder & CEO**: John Smith has been leading Hutech Solutions since 2015, bringing over 15 years of experience in technology innovation and business strategy.

**Key Leadership Team**:
- **CTO**: Sarah Johnson - Expert in cloud architecture and AI solutions
- **VP of Engineering**: Mike Chen - Specializes in scalable software development
- **Head of Operations**: Lisa Rodriguez - Ensures seamless project delivery`,
        related_content: [
          {
            title: "About Our Leadership",
            url: "https://hutechsolutions.com/about/leadership",
            image: "https://hutechsolutions.com/wp-content/uploads/2024/08/hutech-logo-1.svg"
          }
        ],
        recommendations: [
          "What is our company history?",
          "Tell me about our team size",
          "What makes Hutech unique?"
        ]
      };
    }

    // Office locations
    if (lowerQuery.includes('office') || lowerQuery.includes('location')) {
      return {
        answer: `## Our Global Presence

We have offices strategically located across multiple continents to serve our clients better:

[TABLE:Office Locations]`,
        tables: [{
          title: "Office Locations",
          headers: ["Location", "Address"],
          rows: [
            ["Bengaluru (Corporate Office)", "Humantech Solutions India Pvt, Ltd, 163, 1st Floor, 9th Main Road, Bengaluru, Karnataka, India"],
            ["USA (Bentonville)", "1205, SE 33rd Street, Bentonville, AR 72712, USA"],
            ["USA (Wilmington)", "3411, Silverside Road, Tatnall Building #104, Wilmington, DE 19810, USA"],
            ["Ireland", "46 Ridgewood Manor, Melitta Road, Kildare, Ireland"],
            ["Singapore", "105 Cecil Street, The Octagon, Singapore - 069534"]
          ]
        }],
        related_content: [
          {
            title: "Contact Our Offices",
            url: "https://hutechsolutions.com/contact",
            image: "https://hutechsolutions.com/wp-content/uploads/2024/08/hutech-logo-1.svg"
          }
        ],
        recommendations: [
          "What are your contact details?",
          "How can I schedule a consultation?",
          "What are your operating hours?"
        ]
      };
    }

    // Services
    if (lowerQuery.includes('service') || (lowerQuery.includes('what') && lowerQuery.includes('provide'))) {
      return {
        answer: `## Our Services

We provide comprehensive technology solutions across multiple domains:

### **Software Development**
- Custom web and mobile applications
- Enterprise software solutions
- API development and integration

### **Cloud Services**
- Cloud migration and optimization
- DevOps and infrastructure management
- Scalable cloud architecture

### **AI & Machine Learning**
- Intelligent automation solutions
- Data analytics and insights
- Machine learning model development

### **Digital Transformation**
- Legacy system modernization
- Process automation
- Digital strategy consulting`,
        related_content: [
          {
            title: "Our Service Portfolio",
            url: "https://hutechsolutions.com/services",
            image: "https://hutechsolutions.com/wp-content/uploads/2024/08/hutech-logo-1.svg"
          }
        ],
        recommendations: [
          "What industries do you serve?",
          "Tell me about your tech stack",
          "What certifications do you have?"
        ]
      };
    }

    // Industries
    if (lowerQuery.includes('industr')) {
      return {
        answer: `## Industries We Serve

We have extensive experience across various industry verticals:

**💰 Financial Services**
- Banking and fintech solutions
- Payment processing systems
- Regulatory compliance tools

**🏥 Healthcare**
- Electronic health records
- Telemedicine platforms
- Healthcare analytics

**🛒 E-commerce & Retail**
- Online marketplaces
- Inventory management systems
- Customer experience platforms

**🏭 Manufacturing**
- Supply chain optimization
- IoT-enabled solutions
- Quality management systems

**📚 Education**
- Learning management systems
- Educational technology platforms
- Student information systems`,
        related_content: [
          {
            title: "Industry Solutions",
            url: "https://hutechsolutions.com/industries",
            image: "https://hutechsolutions.com/wp-content/uploads/2024/08/hutech-logo-1.svg"
          }
        ],
        recommendations: [
          "What services do you provide?",
          "Tell me about your certifications",
          "What is your tech stack?"
        ]
      };
    }

    // Stats
    if (lowerQuery.includes('stat') || lowerQuery.includes('impressive')) {
      return {
        answer: `## Impressive Company Statistics

Here are some key metrics that showcase our growth and success:

**📈 Business Growth**
- **500+** Successful projects delivered
- **8+ years** in business
- **98%** Client satisfaction rate
- **50+** Team members globally

**��� Global Reach**
- **5** Office locations worldwide
- **25+** Countries served
- **100+** Happy clients

**⚡ Technical Excellence**
- **99.9%** Uptime guarantee
- **24/7** Support coverage
- **CMMI Level 3** Certified
- **ISO 27001** Compliant`,
        related_content: [
          {
            title: "Company Statistics",
            url: "https://hutechsolutions.com/about/stats",
            image: "https://hutechsolutions.com/wp-content/uploads/2024/08/hutech-logo-1.svg"
          }
        ],
        recommendations: [
          "What certifications do you have?",
          "Tell me about your tech stack",
          "Where are your offices located?"
        ]
      };
    }

    // Certifications
    if (lowerQuery.includes('certification') || lowerQuery.includes('certified')) {
      return {
        answer: `## Our Certifications & Compliance

We maintain the highest standards through various certifications:

**🏆 Quality Standards**
- **CMMI Level 3** - Process maturity and quality assurance
- **ISO 9001:2015** - Quality management systems
- **ISO 27001** - Information security management

**☁️ Cloud Certifications**
- **AWS Certified Solutions Architect**
- **Microsoft Azure Certified**
- **Google Cloud Professional**

**🔒 Security & Compliance**
- **SOC 2 Type II** Compliant
- **GDPR** Compliant
- **HIPAA** Ready for healthcare projects`,
        related_content: [
          {
            title: "Our Certifications",
            url: "https://hutechsolutions.com/certifications",
            image: "https://hutechsolutions.com/wp-content/uploads/2024/08/hutech-logo-1.svg"
          }
        ],
        recommendations: [
          "What is your tech stack?",
          "Tell me about your services",
          "What are some impressive stats?"
        ]
      };
    }

    // Tech Stack
    if (lowerQuery.includes('tech') && lowerQuery.includes('stack')) {
      return {
        answer: `## Our Technology Stack

We use cutting-edge technologies to deliver robust solutions:

**���️ Frontend Technologies**
- React, Angular, Vue.js
- TypeScript, JavaScript
- Tailwind CSS, Material-UI

**⚙️ Backend Technologies**
- Node.js, Python, Java
- .NET Core, Go
- Express.js, Django, Spring Boot

**☁️ Cloud & Infrastructure**
- AWS, Azure, Google Cloud
- Docker, Kubernetes
- Terraform, Jenkins

**📊 Databases**
- PostgreSQL, MySQL
- MongoDB, Redis
- Elasticsearch

**🤖 AI/ML Technologies**
- TensorFlow, PyTorch
- OpenAI GPT, Langchain
- Scikit-learn, Pandas`,
        related_content: [
          {
            title: "Technology Stack",
            url: "https://hutechsolutions.com/technology",
            image: "https://hutechsolutions.com/wp-content/uploads/2024/08/hutech-logo-1.svg"
          }
        ],
        recommendations: [
          "What certifications do you have?",
          "What industries do you serve?",
          "Tell me about your services"
        ]
      };
    }

    // Contact
    if (lowerQuery.includes('contact') || lowerQuery.includes('reach') || lowerQuery.includes('phone') || lowerQuery.includes('email')) {
      return {
        answer: `## Contact Information

Get in touch with us through multiple channels:

**📧 Email**
- General Inquiries: [info@hutechsolutions.com](mailto:info@hutechsolutions.com)
- Sales: [sales@hutechsolutions.com](mailto:sales@hutechsolutions.com)
- Support: [support@hutechsolutions.com](mailto:support@hutechsolutions.com)

**📞 Phone Numbers**
- [ICON:phone] **India Office**: [+91 80 4040 5555](tel:+918040405555)
- [ICON:phone] **USA Office**: [+1 (479) 555-0123](tel:+14795550123)
- [ICON:mobile] **24/7 Support**: [+91 99999 88888](tel:+919999988888)

**🌐 Online**
- Website: [https://hutechsolutions.com](https://hutechsolutions.com)
- LinkedIn: [@HutechSolutions](https://linkedin.com/company/hutechsolutions)
- Twitter: [@HutechSolutions](https://twitter.com/hutechsolutions)

**📍 Corporate Address**
[ICON:location] Humantech Solutions India Pvt, Ltd
163, 1st Floor, 9th Main Road
Bengaluru, Karnataka, India`,
        file_links: [
          {
            title: "Company Brochure",
            url: "https://hutechsolutions.com/brochure.pdf"
          },
          {
            title: "Service Catalog",
            url: "https://hutechsolutions.com/services.pdf"
          }
        ],
        related_content: [
          {
            title: "Contact Information",
            url: "https://hutechsolutions.com/contact",
            image: "https://hutechsolutions.com/wp-content/uploads/2024/08/hutech-logo-1.svg"
          }
        ],
        recommendations: [
          "What are your operating hours?",
          "How can I schedule a consultation?",
          "Where are your office locations?"
        ]
      };
    }

    // Default response for other queries
    return {
      answer: `## Thank you for your question!

I'm Husqy, your AI assistant for Hutech Solutions. I can help you learn about:

- **Company Information** - Our leadership, history, and values
- **Services** - Software development, cloud solutions, AI/ML
- **Global Presence** - Office locations and contact details
- **Technical Expertise** - Our tech stack and certifications
- **Industry Experience** - Sectors we serve and success stories

Feel free to ask me anything about Hutech Solutions! You can also click on the suggested questions below for quick answers.`,
      related_content: [
        {
          title: "About Hutech Solutions",
          url: "https://hutechsolutions.com/about",
          image: "https://hutechsolutions.com/wp-content/uploads/2024/08/hutech-logo-1.svg"
        }
      ],
      recommendations: [
        "Who is the founder/CEO?",
        "What services do you provide?",
        "Where are your offices?",
        "What is your tech stack?",
        "Give me your contact details"
      ]
    };
  };

  const questionCards: QuestionCard[] = [
    {
      icon: '👤',
      title: 'Founder/CEO',
      description: 'Who is the founder/who is the CEO?',
      category: 'About'
    },
    {
      icon: '🏢',
      title: 'Offices',
      description: 'Where are our offices?',
      category: 'Location'
    },
    {
      icon: '⚙️',
      title: 'Services',
      description: 'What services do we provide?',
      category: 'Services'
    },
    {
      icon: '��',
      title: 'Industries',
      description: 'What industries do we serve?',
      category: 'Industries'
    },
    {
      icon: '📊',
      title: 'Stats',
      description: 'What are some impressive stats about Hutech?',
      category: 'Statistics'
    },
    {
      icon: '🏆',
      title: 'Certifications',
      description: 'What certifications do we have?',
      category: 'Qualifications'
    },
    {
      icon: '💻',
      title: 'Tech Stack',
      description: 'What is our tech stack?',
      category: 'Technology'
    },
    {
      icon: '������',
      title: 'Contact',
      description: 'Give me your contact details.',
      category: 'Contact'
    }
  ];

  const sendMessage = async (query?: string) => {
    const messageText = query || inputValue.trim();
    if (!messageText || isTransitioning) return;

    console.log('Sending message:', messageText);

    // Start the ChatGPT-like transition animation
    setIsTransitioning(true);
    setSearchInitiated(true);
    setScrollTriggered(false);

    // Wait for search bar slide down animation, then show chat page
    setTimeout(() => {
      setShowChatContent(true);
      setCurrentPage('chat');
      setIsTransitioning(false);

      // Start chat search bar entrance animation
      setChatSearchEntering(true);

      // Remove entrance animation class after animation completes
      setTimeout(() => {
        setChatSearchEntering(false);
        setIsSearching(true);
      }, 500);
    }, 600); // Wait for search bar slide down (600ms)

    const userMessage: Message = {
      id: Date.now(),
      text: messageText,
      isUser: true,
      timestamp: new Date()
    };

    setMessages(prev => [...prev, userMessage]);
    setInputValue('');
    setIsLoading(true);

    // Create a timeout promise that rejects after 3 seconds
    const timeoutPromise = new Promise((_, reject) => {
      setTimeout(() => {
        reject(new Error('Request timeout - using mock response'));
      }, 3000);
    });

    // Create the fetch promise
    const fetchPromise = fetch('http://localhost:3001/query', {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({ query: messageText }),
    });

    try {
      // Race between fetch and timeout
      const response = await Promise.race([fetchPromise, timeoutPromise]) as Response;

      if (!response.ok) {
        const errorText = await response.text();
        throw new Error(`HTTP error! status: ${response.status}. Response: ${errorText}`);
      }

      const data = await response.text();
      let botResponse: BotResponse;

      try {
        const jsonResponse = JSON.parse(data);
        if (jsonResponse.response) {
          botResponse = jsonResponse.response;
        } else {
          botResponse = { answer: data };
        }
      } catch (parseError) {
        botResponse = { answer: data };
      }

      const botMessage: Message = {
        id: Date.now() + 1,
        text: botResponse.answer || "Sorry, I couldn't process your request.",
        isUser: false,
        timestamp: new Date(),
        response: botResponse,
        query: messageText // Store the user's question
      };

      setMessages(prev => [...prev, botMessage]);
    } catch (error: any) {
      // Handle different types of fetch errors gracefully
      if (error.message === 'Request timeout - using mock response') {
        console.log('Request timeout - falling back to mock response');
      } else if (error instanceof TypeError && error.message.includes('Failed to fetch')) {
        console.log('Network error detected - falling back to mock response');
      } else {
        console.log('Backend not available, using mock response:', error.message || error);
      }

      // Always use mock response as fallback when backend is unavailable
      try {
        const mockResponse = getMockResponse(messageText);
        const botMessage: Message = {
          id: Date.now() + 1,
          text: mockResponse.answer || "Sorry, I couldn't process your request.",
          isUser: false,
          timestamp: new Date(),
          response: mockResponse,
          query: messageText
        };
        setMessages(prev => [...prev, botMessage]);
      } catch (mockError) {
        console.error('Error with mock response:', mockError);
        // Ultimate fallback
        const fallbackMessage: Message = {
          id: Date.now() + 1,
          text: "I'm currently experiencing technical difficulties. Please try again later.",
          isUser: false,
          timestamp: new Date(),
          query: messageText
        };
        setMessages(prev => [...prev, fallbackMessage]);
      }
    } finally {
      setIsLoading(false);
    }
  };

  const handleSuggestionClick = (suggestion: string) => {
    setInputValue(suggestion);
    setTimeout(() => {
      sendMessage(suggestion);
    }, 100);
  };

  const handleCardClick = (card: QuestionCard) => {
    sendMessage(card.description);
  };

  const handleFormSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!hasInputText && !isListening) {
      // Start voice recognition if no text and not already listening
      startListening();
    } else if (hasInputText) {
      // Send message if there's text
      sendMessage();
    }
  };

  const handleVoiceButtonClick = () => {
    if (isListening) {
      stopListening();
    } else if (!hasInputText) {
      startListening();
    }
  };

  const clearChat = () => {
    setMessages([
      {
        id: 1,
        text: "Hello! I am your AI partner, Husqy. How can I help you today?",
        isUser: false,
        timestamp: new Date()
      }
    ]);
    setShowMenu(false);
    // Keep chat content visible after clearing
  };

  const newChat = () => {
    setShowChatContent(false);
    setCurrentPage('client');
    setInputValue('');
    setShowMenu(false);
    setScrollTriggered(false);
    setSearchInitiated(false);
    setIsSearching(false);
    setIsTransitioning(false);
    setChatSearchEntering(false);
  };

  const handleNavClick = (navItem: string) => {
    setActiveNavItem(navItem);

    // Reset to client view for all nav items
    setShowChatContent(false);
    setCurrentPage('client');
    setSearchInitiated(false);
    setScrollTriggered(false);
    setIsTransitioning(false);
    setIsSearching(false);
    setChatSearchEntering(false);
  };

  if (currentPage === 'client') {
    return (
      <div className={`client-page ${showChatContent ? 'fade-out' : ''} ${isTransitioning ? 'transitioning' : ''}`}>
        {/* Header */}
        <header className="client-header">
          <div className="header-content">
            <div className="logo-section">
              <img
                src="https://hutechsolutions.com/wp-content/uploads/2024/08/hutech-logo-1.svg"
                alt="Hutech Solutions"
                className="hutech-logo"
              />
              <img
                src="https://hutechsolutions.com/wp-content/uploads/2024/08/cmmi-level3-logo.svg"
                alt="CMMI Level 3"
                className="cmmi-logo"
              />
            </div>
            <nav className="nav-menu">
              <button
                className={`nav-button ${activeNavItem === 'Home' ? 'active' : ''}`}
                onClick={() => handleNavClick('Home')}
              >
                Home
              </button>
              <button
                className={`nav-button ${activeNavItem === 'Features' ? 'active' : ''}`}
                onClick={() => handleNavClick('Features')}
              >
                Features
              </button>
              <button
                className={`nav-button ${activeNavItem === 'Services' ? 'active' : ''}`}
                onClick={() => handleNavClick('Services')}
              >
                Services
              </button>
              <button
                className={`nav-button ${activeNavItem === 'About' ? 'active' : ''}`}
                onClick={() => handleNavClick('About')}
              >
                About
              </button>
              <button
                className={`nav-button ${activeNavItem === 'Contact' ? 'active' : ''}`}
                onClick={() => handleNavClick('Contact')}
              >
                Contact
              </button>
              <button
                className={`nav-button ${activeNavItem === 'Chat' ? 'active' : ''}`}
                onClick={() => handleNavClick('Chat')}
              >
                💬 Chat
              </button>
            </nav>
          </div>
        </header>

        {/* Main Content */}
        <main className="client-main">
          <div className="welcome-section">
            <h1 className="welcome-title">
              <strong>Your AI Partner, <span className="ai-text husqy-gradient">Husqy</span>!</strong>
            </h1>
            <p className="welcome-subtitle">
              I'm here to help you explore Hutech Solutions' cutting-edge technology and IT services. Whether you're curious about our cutting-edge technology or need details on our IT services, feel free to ask.
            </p>
          </div>

          {/* Search Bar */}
          <div className={`client-search-container ${isTransitioning ? 'search-moving' : ''}`}>
            <form onSubmit={handleFormSubmit} className="client-search-form">
              <div className="search-input-wrapper">
                <input
                  type="text"
                  placeholder="🎤 Ask me anything..."
                  value={inputValue}
                  onChange={(e) => setInputValue(e.target.value)}
                  className="client-search-input"
                  disabled={isLoading}
                />
                <button
                  type="submit"
                  className={`search-send-button ${!hasInputText ? 'voice-mode' : 'send-mode'} ${isListening ? 'listening' : ''}`}
                  disabled={isLoading || isTransitioning}
                >
                  <svg xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" strokeWidth="2" stroke="currentColor" className="w-5 h-5">
                    <path strokeLinecap="round" strokeLinejoin="round" d="M6 12L3.269 3.126A59.768 59.768 0 0121.485 12 59.77 59.77 0 713.27 20.876L5.999 12zm0 0h7.5" />
                  </svg>
                </button>
              </div>
            </form>
          </div>

          {/* Question Cards - Horizontal Scroll */}
          <div className={`question-cards-container ${isTransitioning ? 'cards-disappearing' : ''}`}>
            <div className="question-cards-scroll">
              {questionCards.map((card, index) => (
                <div
                  key={index}
                  className="question-card-horizontal"
                  onClick={() => handleCardClick(card)}
                >
                  <div className="card-icon">{card.icon}</div>
                  <div className="card-content">
                    <h3 className="card-title">{card.title}</h3>
                    <p className="card-description">{card.description}</p>
                  </div>
                </div>
              ))}
            </div>
          </div>
        </main>
      </div>
    );
  }

  // Chat Page
  return (
    <div className={`bg-white body ${showChatContent ? 'fade-in' : ''} ${searchInitiated && !scrollTriggered ? 'page-transition-enter-active' : ''} ${scrollTriggered ? 'page-transition-instant' : ''} ${isSearching ? 'chat-searching' : ''} ${chatSearchEntering ? 'chat-page-entering' : ''}`} id='body'>
      {/* Header - Same as client page */}
      <header className="client-header">
        <div className="header-content">
          <div className="logo-section">
            <img
              src="https://hutechsolutions.com/wp-content/uploads/2024/08/hutech-logo-1.svg"
              alt="Hutech Solutions"
              className="hutech-logo"
            />
            <img
              src="https://hutechsolutions.com/wp-content/uploads/2024/08/cmmi-level3-logo.svg"
              alt="CMMI Level 3"
              className="cmmi-logo"
            />
          </div>
          <nav className="nav-menu">
            <button
              className={`nav-button ${activeNavItem === 'Home' ? 'active' : ''}`}
              onClick={() => handleNavClick('Home')}
            >
              Home
            </button>
            <button
              className={`nav-button ${activeNavItem === 'Features' ? 'active' : ''}`}
              onClick={() => handleNavClick('Features')}
            >
              Features
            </button>
            <button
              className={`nav-button ${activeNavItem === 'Services' ? 'active' : ''}`}
              onClick={() => handleNavClick('Services')}
            >
              Services
            </button>
            <button
              className={`nav-button ${activeNavItem === 'About' ? 'active' : ''}`}
              onClick={() => handleNavClick('About')}
            >
              About
            </button>
            <button
              className={`nav-button ${activeNavItem === 'Contact' ? 'active' : ''}`}
              onClick={() => handleNavClick('Contact')}
            >
              Contact
            </button>
            <button
              className={`nav-button ${activeNavItem === 'Chat' ? 'active' : ''}`}
              onClick={() => handleNavClick('Chat')}
            >
              💬 Chat
            </button>
          </nav>
        </div>
      </header>

      {/* Chat History Panel */}
      <div id="chat-history" className="chat-history-container" ref={chatHistoryRef}>
        {messages.map((message) => (
          <div key={message.id} className="mb-1">
            {message.isUser ? (
              <UserMessage text={message.text} />
            ) : (
              <BotMessage message={message} onSuggestionClick={handleSuggestionClick} />
            )}
          </div>
        ))}
        
        {isLoading && <LoadingMessage />}
      </div>

      {/* Chat Input Form with Menu - Now uses fixed positioning from CSS */}
      <div className="">
        <div className={`chat-search-container ${chatSearchEntering ? 'chat-search-entering' : ''}`}>
          <form id="chat-form" className="chat-search-form" onSubmit={handleFormSubmit}>
            <div className="chat-input-wrapper" ref={menuRef}>
              <input
                id="user-input"
                type="text"
                placeholder="🎤 Ask me anything..."
                value={inputValue}
                onChange={(e) => setInputValue(e.target.value)}
                disabled={isLoading}
                className={`chat-search-input ${isLoading ? 'searching' : ''}`}
              />

              {/* Three Dots Menu Inside Input */}
              <button
                type="button"
                onClick={() => setShowMenu(!showMenu)}
                className="chat-menu-button-inside"
              >
                <div className="three-dots-vertical">
                  <div className="dot"></div>
                  <div className="dot"></div>
                  <div className="dot"></div>
                </div>
              </button>

              <button
                type="submit"
                disabled={(!hasInputText && !isLoading) || isTransitioning}
                className={`chat-send-button ${!hasInputText ? 'voice-mode' : 'send-mode'} ${isLoading ? 'searching' : ''} ${isListening ? 'listening' : ''}`}
              >
                {isListening ? (
                  // Listening animation
                  <div className="listening-animation">
                    <div className="listening-dot"></div>
                    <div className="listening-dot"></div>
                    <div className="listening-dot"></div>
                  </div>
                ) : isLoading ? (
                  <div className="searching-animation">
                    <div className="dot"></div>
                    <div className="dot"></div>
                    <div className="dot"></div>
                  </div>
                ) : !hasInputText ? (
                    // Voice microphone icon
                    <svg xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" strokeWidth="2" stroke="currentColor" className="w-5 h-5">
                      <path strokeLinecap="round" strokeLinejoin="round" d="M12 1a3 3 0 0 0-3 3v8a3 3 0 0 0 6 0V4a3 3 0 0 0-3-3z" />
                      <path strokeLinecap="round" strokeLinejoin="round" d="M19 10v2a7 7 0 0 1-14 0v-2" />
                      <path strokeLinecap="round" strokeLinejoin="round" d="M12 19v4" />
                      <path strokeLinecap="round" strokeLinejoin="round" d="M8 23h8" />
                    </svg>
                  ) : (
                  <svg xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" strokeWidth="2" stroke="currentColor" className="w-5 h-5">
                    <path strokeLinecap="round" strokeLinejoin="round" d="M6 12L3.269 3.126A59.768 59.768 0 0121.485 12 59.77 59.77 0 013.27 20.876L5.999 12zm0 0h7.5" />
                  </svg>
                )}
              </button>

              {showMenu && (
                <div className="chat-menu-dropdown">
                  <button
                    onClick={newChat}
                    className="menu-item"
                  >
                    <div className="menu-icon">
                      <svg xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" strokeWidth="1.5" stroke="currentColor" className="w-5 h-5">
                        <path strokeLinecap="round" strokeLinejoin="round" d="M12 4.5v15m7.5-7.5h-15" />
                      </svg>
                    </div>
                    <span>New Chat</span>
                  </button>
                  <button
                    onClick={clearChat}
                    className="menu-item"
                  >
                    <div className="menu-icon">
                      <svg xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" strokeWidth="1.5" stroke="currentColor" className="w-5 h-5">
                        <path strokeLinecap="round" strokeLinejoin="round" d="M14.74 9l-.346 9m-4.788 0L9.26 9m9.968-3.21c.342.052.682.107 1.022.166m-1.022-.165L18.16 19.673a2.25 2.25 0 01-2.244 2.077H8.084a2.25 2.25 0 01-2.244-2.077L4.772 5.79m14.456 0a48.108 48.108 0 00-3.478-.397m-12 .562c.34-.059.68-.114 1.022-.165m0 0a48.11 48.11 0 013.478-.397m7.5 0v-.916c0-1.18-.91-2.164-2.09-2.201a51.964 51.964 0 00-3.32 0c-1.18.037-2.09 1.022-2.09 2.201v.916m7.5 0a48.667 48.667 0 00-7.5 0" />
                    </svg>
                  </div>
                  <span>Clear Chat</span>
                </button>
              </div>
            )}
            </div>
          </form>
        </div>
      </div>
    </div>
  );
}

const UserMessage: React.FC<{ text: string }> = ({ text }) => {
  return (
    <div className="flex justify-end">
      <div className="rounded-xl rounded-br-none p-4 shadow-md chat-bubble-user prose text-sm max-w-lg">
        <div dangerouslySetInnerHTML={{ __html: marked.parse(text) as string }} />
      </div>
    </div>
  );
};

const MessageActions: React.FC<{
  message: Message;
}> = ({ message }) => {
  const [showExportDropdown, setShowExportDropdown] = useState(false);
  const [isLiked, setIsLiked] = useState(false);
  const [isDisliked, setIsDisliked] = useState(false);
  const dropdownRef = useRef<HTMLDivElement>(null);

  // Close dropdown when clicking outside
  useEffect(() => {
    const handleClickOutside = (event: MouseEvent) => {
      if (dropdownRef.current && !dropdownRef.current.contains(event.target as Node)) {
        setShowExportDropdown(false);
      }
    };

    document.addEventListener('mousedown', handleClickOutside);
    return () => {
      document.removeEventListener('mousedown', handleClickOutside);
    };
  }, []);

  const copyToClipboard = (text: string) => {
    return new Promise<void>((resolve, reject) => {
      // Try modern clipboard API first, but with proper error handling
      if (navigator.clipboard && window.isSecureContext) {
        navigator.clipboard.writeText(text)
          .then(() => resolve())
          .catch(() => {
            // If clipboard API fails, fall back to textarea method
            fallbackCopyTextToClipboard(text, resolve, reject);
          });
      } else {
        // Use fallback method directly
        fallbackCopyTextToClipboard(text, resolve, reject);
      }
    });
  };

  const fallbackCopyTextToClipboard = (text: string, resolve: () => void, reject: (err: any) => void) => {
    const textArea = document.createElement('textarea');
    textArea.value = text;

    // Make the textarea out of viewport but still accessible
    textArea.style.position = 'fixed';
    textArea.style.left = '-999999px';
    textArea.style.top = '-999999px';
    textArea.style.width = '2em';
    textArea.style.height = '2em';
    textArea.style.padding = '0';
    textArea.style.border = 'none';
    textArea.style.outline = 'none';
    textArea.style.boxShadow = 'none';
    textArea.style.background = 'transparent';
    textArea.setAttribute('readonly', '');
    textArea.style.userSelect = 'text';

    document.body.appendChild(textArea);

    // Focus and select with better browser compatibility
    if (textArea.select) {
      textArea.focus();
      textArea.select();
    } else if (textArea.setSelectionRange) {
      textArea.focus();
      textArea.setSelectionRange(0, textArea.value.length);
    }

    try {
      const successful = document.execCommand('copy');
      document.body.removeChild(textArea);

      if (successful) {
        resolve();
      } else {
        // Final fallback: try selection API
        try {
          const selection = window.getSelection();
          const range = document.createRange();
          range.selectNodeContents(textArea);
          selection?.removeAllRanges();
          selection?.addRange(range);
          const copySuccess = document.execCommand('copy');
          selection?.removeAllRanges();

          if (copySuccess) {
            resolve();
          } else {
            reject(new Error('All copy methods failed'));
          }
        } catch (selectionError) {
          reject(new Error('Copy command and selection both failed'));
        }
      }
    } catch (err) {
      document.body.removeChild(textArea);
      reject(err);
    }
  };

  const handleCopy = () => {
    let textToCopy = '';

    // Add header with logo reference
    textToCopy += '=== HUTECH SOLUTIONS CHAT RESPONSE ===\n';
    textToCopy += 'Logo: https://cdn.builder.io/api/v1/image/assets%2F41f6a417c3784adab15b5fb354b95e02%2F5656010f648f4224b4471d9315d3089c?format=webp&width=800\n';
    textToCopy += `Generated on: ${new Date().toLocaleString()}\n\n`;

    // Add question (if available from message context)
    if (message.query) {
      textToCopy += `QUESTION: ${message.query}\n`;
      textToCopy += '='.repeat(50) + '\n\n';
    }

    // Add answer in plain text (clean HTML tags and preserve structure)
    const answerText = message.text
      ?.replace(/<br\s*\/?>/gi, '\n')
      ?.replace(/<\/?[^>]+(>|$)/g, '')
      ?.replace(/&nbsp;/g, ' ')
      ?.replace(/&amp;/g, '&')
      ?.replace(/&lt;/g, '<')
      ?.replace(/&gt;/g, '>')
      ?.replace(/&quot;/g, '"')
      ?.replace(/&#39;/g, "'")
      ?.trim() || '';

    textToCopy += `ANSWER:\n${answerText}\n\n`;

    // Add tables if available
    if (message.response?.tables && message.response.tables.length > 0) {
      textToCopy += 'TABLES:\n';
      textToCopy += '-'.repeat(30) + '\n';
      message.response.tables.forEach(table => {
        textToCopy += `\n${table.title}:\n`;
        if (table.headers && table.headers.length > 0) {
          textToCopy += table.headers.join(' | ') + '\n';
          textToCopy += table.headers.map(() => '---').join(' | ') + '\n';
        }
        table.rows.forEach(row => {
          textToCopy += row.join(' | ') + '\n';
        });
        textToCopy += '\n';
      });
      textToCopy += '\n';
    }

    // Add related content with images
    if (message.response?.related_content && message.response.related_content.length > 0) {
      textToCopy += 'RELATED CONTENT:\n';
      textToCopy += '-'.repeat(30) + '\n';
      message.response.related_content.forEach(item => {
        textToCopy += `Title: ${item.title}\n`;
        textToCopy += `URL: ${item.url}\n`;
        if (item.image && item.image !== "No image found.") {
          textToCopy += `Image: ${item.image}\n`;
        }
        textToCopy += '\n';
      });
    }

    // Add file links if available
    if (message.response?.file_links && message.response.file_links.length > 0) {
      textToCopy += 'FILE DOWNLOADS:\n';
      textToCopy += '-'.repeat(30) + '\n';
      message.response.file_links.forEach(link => {
        textToCopy += `${link.title}: ${link.url}\n`;
      });
      textToCopy += '\n';
    }

    // Add recommendations if available
    if (message.response?.recommendations && message.response.recommendations.length > 0) {
      textToCopy += 'SUGGESTED QUESTIONS:\n';
      textToCopy += '-'.repeat(30) + '\n';
      message.response.recommendations.forEach((rec, index) => {
        textToCopy += `${index + 1}. ${rec}\n`;
      });
      textToCopy += '\n';
    }

    // Add footer
    textToCopy += '='.repeat(50) + '\n';
    textToCopy += 'Powered by Hutech Solutions AI Assistant\n';
    textToCopy += 'Visit: https://hutechsolutions.com\n';

    copyToClipboard(textToCopy)
      .then(() => {
        alert('✅ Complete content copied to clipboard successfully!');
      })
      .catch((err) => {
        console.error('Copy failed:', err);
        // Show the content in a modal or alert for manual copying
        const copyText = `Copy failed due to browser restrictions. Please manually copy this content:\n\n${textToCopy}`;
        alert(copyText);
      });
  };

  const handleShare = () => {
    const currentUrl = window.location.href;
    copyToClipboard(currentUrl)
      .then(() => {
        alert('URL copied to clipboard!');
      })
      .catch((err) => {
        console.error('Share failed:', err);
        // Show URL in a way that's easy to copy
        const shareText = `Share failed due to browser restrictions. Please manually copy this URL:\n\n${currentUrl}`;
        alert(shareText);
      });
  };

  const generatePDF = async () => {
    try {
      const pdf = new jsPDF();
      const pageWidth = pdf.internal.pageSize.getWidth();
      const pageHeight = pdf.internal.pageSize.getHeight();
      const margin = 20;
      const lineHeight = 7;
      let yPosition = margin;

      // Helper function to add text with word wrapping
      const addTextToPDF = (text: string, fontSize: number = 10, isBold: boolean = false) => {
        pdf.setFontSize(fontSize);
        pdf.setFont('helvetica', isBold ? 'bold' : 'normal');

        const lines = pdf.splitTextToSize(text, pageWidth - 2 * margin);
        lines.forEach((line: string) => {
          if (yPosition > pageHeight - margin) {
            pdf.addPage();
            yPosition = margin;
          }
          pdf.text(line, margin, yPosition);
          yPosition += lineHeight;
        });
      };

      // Add Hutech logo placeholder text and header
      addTextToPDF('🏢 HUTECH SOLUTIONS', 18, true);
      addTextToPDF('Logo: https://cdn.builder.io/api/v1/image/assets%2F41f6a417c3784adab15b5fb354b95e02%2F5656010f648f4224b4471d9315d3089c?format=webp&width=800', 8);
      yPosition += 5;
      addTextToPDF('Connecting People and Technology', 12);
      yPosition += 10;
      addTextToPDF('AI Assistant Response', 14, true);
      yPosition += 5;
      addTextToPDF(`Generated on: ${new Date().toLocaleString()}`, 10);
      yPosition += 15;

      // Add horizontal line
      pdf.setLineWidth(0.5);
      pdf.line(margin, yPosition, pageWidth - margin, yPosition);
      yPosition += 10;

      // Add question
      if (message.query) {
        addTextToPDF('QUESTION:', 12, true);
        yPosition += 2;
        addTextToPDF(message.query, 10);
        yPosition += 10;
      }

      // Add answer
      addTextToPDF('ANSWER:', 12, true);
      yPosition += 2;
      const cleanAnswerText = message.text
        ?.replace(/<br\s*\/?>/gi, '\n')
        ?.replace(/<\/?[^>]+(>|$)/g, '')
        ?.replace(/&nbsp;/g, ' ')
        ?.replace(/&amp;/g, '&')
        ?.replace(/&lt;/g, '<')
        ?.replace(/&gt;/g, '>')
        ?.replace(/&quot;/g, '"')
        ?.replace(/&#39;/g, "'")
        ?.trim() || '';
      addTextToPDF(cleanAnswerText, 10);
      yPosition += 10;

      // Add tables
      if (message.response?.tables && message.response.tables.length > 0) {
        addTextToPDF('TABLES:', 12, true);
        yPosition += 5;

        message.response.tables.forEach(table => {
          addTextToPDF(table.title, 11, true);
          yPosition += 3;

          if (table.headers && table.headers.length > 0) {
            addTextToPDF(table.headers.join(' | '), 9, true);
            addTextToPDF(table.headers.map(() => '---').join(' | '), 9);
          }

          table.rows.forEach(row => {
            addTextToPDF(row.join(' | '), 9);
          });
          yPosition += 5;
        });
      }

      // Add related content
      if (message.response?.related_content && message.response.related_content.length > 0) {
        addTextToPDF('RELATED CONTENT:', 12, true);
        yPosition += 5;

        message.response.related_content.forEach(item => {
          addTextToPDF(`• ${item.title}`, 10, true);
          addTextToPDF(`  URL: ${item.url}`, 9);
          if (item.image && item.image !== "No image found.") {
            addTextToPDF(`  Image: ${item.image}`, 9);
          }
          yPosition += 3;
        });
      }

      // Add file links
      if (message.response?.file_links && message.response.file_links.length > 0) {
        addTextToPDF('FILE DOWNLOADS:', 12, true);
        yPosition += 5;

        message.response.file_links.forEach(link => {
          addTextToPDF(`• ${link.title}: ${link.url}`, 10);
        });
        yPosition += 5;
      }

      // Add recommendations
      if (message.response?.recommendations && message.response.recommendations.length > 0) {
        addTextToPDF('SUGGESTED QUESTIONS:', 12, true);
        yPosition += 5;

        message.response.recommendations.forEach((rec, index) => {
          addTextToPDF(`${index + 1}. ${rec}`, 10);
        });
      }

      // Save the PDF
      const fileName = `hutech-response-${new Date().getTime()}.pdf`;
      pdf.save(fileName);

      alert('✅ PDF file downloaded successfully!');
    } catch (error) {
      console.error('PDF generation failed:', error);
      alert('PDF export failed. Please try again.');
    }
  };

  const generateMarkdown = () => {
    try {
      let markdown = '';

      // Add header with logo
      markdown += '![Hutech Solutions](https://cdn.builder.io/api/v1/image/assets%2F41f6a417c3784adab15b5fb354b95e02%2F5656010f648f4224b4471d9315d3089c?format=webp&width=800)\n\n';
      markdown += '# Hutech Solutions\n';
      markdown += '## *Connecting People and Technology*\n\n';
      markdown += '### AI Assistant Response\n\n';
      markdown += `**Generated on:** ${new Date().toLocaleString()}\n\n`;
      markdown += '---\n\n';

      // Add question
      if (message.query) {
        markdown += `## ❓ Question\n\n`;
        markdown += `> ${message.query}\n\n`;
      }

      // Add answer with proper markdown formatting
      markdown += `## ���� Answer\n\n`;

      // Clean and preserve markdown structure from the original text
      const cleanAnswerText = message.text
        ?.replace(/<br\s*\/?>/gi, '\n')
        ?.replace(/<\/?[^>]+(>|$)/g, '')
        ?.replace(/&nbsp;/g, ' ')
        ?.replace(/&amp;/g, '&')
        ?.replace(/&lt;/g, '<')
        ?.replace(/&gt;/g, '>')
        ?.replace(/&quot;/g, '"')
        ?.replace(/&#39;/g, "'")
        ?.trim() || '';

      markdown += `${cleanAnswerText}\n\n`;

      // Add tables with enhanced formatting
      if (message.response?.tables && message.response.tables.length > 0) {
        markdown += '## 📊 Tables\n\n';
        message.response.tables.forEach((table, index) => {
          markdown += `### Table ${index + 1}: ${table.title}\n\n`;

          if (table.headers && table.headers.length > 0) {
            markdown += '| ' + table.headers.join(' | ') + ' |\n';
            markdown += '|' + table.headers.map(() => ' :--- ').join('|') + '|\n';
          }

          table.rows.forEach(row => {
            markdown += '| ' + row.join(' | ') + ' |\n';
          });
          markdown += '\n';
        });
      }

      // Add related content with better organization
      if (message.response?.related_content && message.response.related_content.length > 0) {
        markdown += '## 🔗 Related Content\n\n';

        message.response.related_content.forEach((item, index) => {
          markdown += `### ${index + 1}. [${item.title}](${item.url})\n\n`;

          if (item.image && item.image !== "No image found.") {
            const imageUrl = item.image || 'https://cdn.builder.io/api/v1/image/assets%2F41f6a417c3784adab15b5fb354b95e02%2F5656010f648f4224b4471d9315d3089c?format=webp&width=800';
            markdown += `![${item.title}](${imageUrl})\n\n`;
          }

          markdown += `**URL:** [${item.url}](${item.url})\n\n`;
        });
      }

      // Add file downloads
      if (message.response?.file_links && message.response.file_links.length > 0) {
        markdown += '## 📁 File Downloads\n\n';
        message.response.file_links.forEach((link, index) => {
          markdown += `${index + 1}. [📄 ${link.title}](${link.url})\n`;
        });
        markdown += '\n';
      }

      // Add suggested questions
      if (message.response?.recommendations && message.response.recommendations.length > 0) {
        markdown += '## 💡 Suggested Questions\n\n';
        message.response.recommendations.forEach((rec, index) => {
          markdown += `${index + 1}. ${rec}\n`;
        });
        markdown += '\n';
      }

      // Add footer
      markdown += '---\n\n';
      markdown += '*Generated by Hutech Solutions AI Assistant*\n\n';
      markdown += 'Visit us at: [https://hutechsolutions.com](https://hutechsolutions.com)\n';

      // Download the file
      const blob = new Blob([markdown], { type: 'text/markdown' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `hutech-response-${new Date().getTime()}.md`;
      a.click();
      URL.revokeObjectURL(url);

      alert('✅ Markdown file downloaded successfully!');
    } catch (error) {
      console.error('Markdown generation failed:', error);
      alert('Markdown export failed. Please try again.');
    }
  };

  const generateDOCX = async () => {
    try {
      const children = [];

      // Header with logo reference
      children.push(
        new Paragraph({
          children: [new TextRun({ text: "🏢 HUTECH SOLUTIONS", bold: true, size: 32 })],
          alignment: AlignmentType.CENTER,
          spacing: { after: 200 }
        }),
        new Paragraph({
          children: [new TextRun({ text: "Logo URL: https://cdn.builder.io/api/v1/image/assets%2F41f6a417c3784adab15b5fb354b95e02%2F5656010f648f4224b4471d9315d3089c?format=webp&width=800", size: 16 })],
          alignment: AlignmentType.CENTER,
          spacing: { after: 200 }
        }),
        new Paragraph({
          children: [new TextRun({ text: "Connecting People and Technology", italics: true, size: 24 })],
          alignment: AlignmentType.CENTER,
          spacing: { after: 200 }
        }),
        new Paragraph({
          children: [new TextRun({ text: "AI Assistant Response", bold: true, size: 28 })],
          alignment: AlignmentType.CENTER,
          spacing: { after: 400 }
        }),
        new Paragraph({
          children: [new TextRun({ text: `Generated on: ${new Date().toLocaleString()}`, size: 20 })],
          spacing: { after: 400 }
        })
      );

      // Question
      if (message.query) {
        children.push(
          new Paragraph({
            children: [new TextRun({ text: "QUESTION:", bold: true, size: 24 })],
            heading: HeadingLevel.HEADING_2,
            spacing: { before: 400, after: 200 }
          }),
          new Paragraph({
            children: [new TextRun({ text: message.query, size: 22 })],
            spacing: { after: 400 }
          })
        );
      }

      // Answer
      children.push(
        new Paragraph({
          children: [new TextRun({ text: "ANSWER:", bold: true, size: 24 })],
          heading: HeadingLevel.HEADING_2,
          spacing: { before: 400, after: 200 }
        })
      );

      const cleanAnswerText = message.text
        ?.replace(/<br\s*\/?>/gi, '\n')
        ?.replace(/<\/?[^>]+(>|$)/g, '')
        ?.replace(/&nbsp;/g, ' ')
        ?.replace(/&amp;/g, '&')
        ?.replace(/&lt;/g, '<')
        ?.replace(/&gt;/g, '>')
        ?.replace(/&quot;/g, '"')
        ?.replace(/&#39;/g, "'")
        ?.trim() || '';

      const answerParagraphs = cleanAnswerText.split('\n').filter(p => p.trim());
      answerParagraphs.forEach(paragraph => {
        children.push(
          new Paragraph({
            children: [new TextRun({ text: paragraph, size: 22 })],
            spacing: { after: 200 }
          })
        );
      });

      // Tables
      if (message.response?.tables && message.response.tables.length > 0) {
        children.push(
          new Paragraph({
            children: [new TextRun({ text: "TABLES:", bold: true, size: 24 })],
            heading: HeadingLevel.HEADING_2,
            spacing: { before: 400, after: 200 }
          })
        );

        message.response.tables.forEach(table => {
          children.push(
            new Paragraph({
              children: [new TextRun({ text: table.title, bold: true, size: 22 })],
              spacing: { before: 200, after: 100 }
            })
          );

          if (table.headers && table.headers.length > 0) {
            children.push(
              new Paragraph({
                children: [new TextRun({ text: table.headers.join(' | '), bold: true, size: 20 })],
                spacing: { after: 100 }
              })
            );
          }

          table.rows.forEach(row => {
            children.push(
              new Paragraph({
                children: [new TextRun({ text: row.join(' | '), size: 20 })],
                spacing: { after: 100 }
              })
            );
          });
        });
      }

      // Related Content
      if (message.response?.related_content && message.response.related_content.length > 0) {
        children.push(
          new Paragraph({
            children: [new TextRun({ text: "RELATED CONTENT:", bold: true, size: 24 })],
            heading: HeadingLevel.HEADING_2,
            spacing: { before: 400, after: 200 }
          })
        );

        message.response.related_content.forEach(item => {
          children.push(
            new Paragraph({
              children: [new TextRun({ text: `• ${item.title}`, bold: true, size: 22 })],
              spacing: { after: 100 }
            }),
            new Paragraph({
              children: [new TextRun({ text: `  URL: ${item.url}`, size: 20 })],
              spacing: { after: 100 }
            })
          );

          if (item.image && item.image !== "No image found.") {
            children.push(
              new Paragraph({
                children: [new TextRun({ text: `  Image: ${item.image}`, size: 20 })],
                spacing: { after: 200 }
              })
            );
          }
        });
      }

      // File Links
      if (message.response?.file_links && message.response.file_links.length > 0) {
        children.push(
          new Paragraph({
            children: [new TextRun({ text: "FILE DOWNLOADS:", bold: true, size: 24 })],
            heading: HeadingLevel.HEADING_2,
            spacing: { before: 400, after: 200 }
          })
        );

        message.response.file_links.forEach(link => {
          children.push(
            new Paragraph({
              children: [new TextRun({ text: `• ${link.title}: ${link.url}`, size: 22 })],
              spacing: { after: 200 }
            })
          );
        });
      }

      // Recommendations
      if (message.response?.recommendations && message.response.recommendations.length > 0) {
        children.push(
          new Paragraph({
            children: [new TextRun({ text: "SUGGESTED QUESTIONS:", bold: true, size: 24 })],
            heading: HeadingLevel.HEADING_2,
            spacing: { before: 400, after: 200 }
          })
        );

        message.response.recommendations.forEach((rec, index) => {
          children.push(
            new Paragraph({
              children: [new TextRun({ text: `${index + 1}. ${rec}`, size: 22 })],
              spacing: { after: 200 }
            })
          );
        });
      }

      // Create document
      const doc = new Document({
        sections: [{
          properties: {},
          children: children
        }]
      });

      // Generate and download
      const buffer = await Packer.toBlob(doc);
      const url = URL.createObjectURL(buffer);
      const a = document.createElement('a');
      a.href = url;
      a.download = `hutech-response-${new Date().getTime()}.docx`;
      a.click();
      URL.revokeObjectURL(url);

      alert('✅ DOCX file downloaded successfully!');
    } catch (error) {
      console.error('DOCX generation failed:', error);
      alert('DOCX export failed. Please try again.');
    }
  };

  const handleLike = () => {
    setIsLiked(!isLiked);
    if (isDisliked) setIsDisliked(false);
  };

  const handleDislike = () => {
    setIsDisliked(!isDisliked);
    if (isLiked) setIsLiked(false);
  };

  return (
    <div className="message-actions flex items-center justify-between px-4 py-2">
      {/* Left side: Share and Export */}
      <div className="flex items-center gap-2">
        {/* Share Button */}
        <button
          onClick={handleShare}
          className="action-button flex items-center gap-1 px-3 py-1.5 text-gray-600 hover:text-gray-800 hover:bg-gray-100 rounded-md transition-colors text-sm"
          title="Share URL"
        >
          <svg xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" strokeWidth="1.5" stroke="currentColor" className="w-4 h-4">
            <path strokeLinecap="round" strokeLinejoin="round" d="M7.217 10.907a2.25 2.25 0 100 2.186m0-2.186c.18.324.283.696.283 1.093s-.103.77-.283 1.093m0-2.186l9.566-5.314m-9.566 7.5l9.566 5.314m0 0a2.25 2.25 0 103.935 2.186 2.25 2.25 0 00-3.935-2.186zm0-12.814a2.25 2.25 0 103.933-2.185 2.25 2.25 0 00-3.933 2.185z" />
          </svg>
          Share
        </button>

        {/* Export Button with Dropdown */}
        <div className="relative" ref={dropdownRef}>
          <button
            onClick={() => setShowExportDropdown(!showExportDropdown)}
            className="action-button flex items-center gap-1 px-3 py-1.5 text-gray-600 hover:text-gray-800 hover:bg-gray-100 rounded-md transition-colors text-sm"
            title="Export content"
          >
            <svg xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" strokeWidth="1.5" stroke="currentColor" className="w-4 h-4">
              <path strokeLinecap="round" strokeLinejoin="round" d="M3 16.5v2.25A2.25 2.25 0 005.25 21h13.5A2.25 2.25 0 0021 18.75V16.5M16.5 12L12 16.5m0 0L7.5 12m4.5 4.5V3" />
            </svg>
            Export
            <svg xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" strokeWidth="1.5" stroke="currentColor" className="w-3 h-3">
              <path strokeLinecap="round" strokeLinejoin="round" d="M19.5 8.25l-7.5 7.5-7.5-7.5" />
            </svg>
          </button>

          {showExportDropdown && (
            <div className="export-dropdown absolute left-0 top-full mt-1 bg-white rounded-md shadow-lg z-10 min-w-32">
              <button
                onClick={async () => {
                  try {
                    await generatePDF();
                    setShowExportDropdown(false);
                  } catch (error) {
                    console.error('PDF export error:', error);
                    alert('PDF export failed. Please try again.');
                  }
                }}
                className="block w-full text-left px-3 py-2 text-sm text-gray-700 hover:bg-gray-100"
                title="Export as PDF (text format)"
              >
                PDF
              </button>
              <button
                onClick={() => {
                  try {
                    generateMarkdown();
                    setShowExportDropdown(false);
                  } catch (error) {
                    console.error('Markdown export error:', error);
                    alert('Markdown export failed. Please try again.');
                  }
                }}
                className="block w-full text-left px-3 py-2 text-sm text-gray-700 hover:bg-gray-100"
                title="Export as Markdown"
              >
                Markdown
              </button>
              <button
                onClick={() => {
                  try {
                    generateDOCX();
                    setShowExportDropdown(false);
                  } catch (error) {
                    console.error('DOCX export error:', error);
                    alert('DOCX export failed. Please try again.');
                  }
                }}
                className="block w-full text-left px-3 py-2 text-sm text-gray-700 hover:bg-gray-100"
                title="Export as DOCX (HTML format)"
              >
                DOCX
              </button>
            </div>
          )}
        </div>
      </div>

      {/* Right side: Copy, Like, and Dislike */}
      <div className="flex items-center gap-2">
        {/* Copy Button */}
        <button
          onClick={handleCopy}
          className="action-button flex items-center gap-1 px-3 py-1.5 text-gray-600 hover:text-gray-800 hover:bg-gray-100 rounded-md transition-colors text-sm"
          title="Copy content"
        >
          <svg xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" strokeWidth="1.5" stroke="currentColor" className="w-4 h-4">
            <path strokeLinecap="round" strokeLinejoin="round" d="M15.666 3.888A2.25 2.25 0 0013.5 2.25h-3c-1.03 0-1.9.693-2.166 1.638m7.332 0c.055.194.084.4.084.612v0a.75.75 0 01-.75.75H9a.75.75 0 01-.75-.75v0c0-.212.03-.418.084-.612m7.332 0c.646.049 1.288.11 1.927.184 1.1.128 1.907 1.077 1.907 2.185V19.5a2.25 2.25 0 01-2.25 2.25H6.75A2.25 2.25 0 014.5 19.5V6.257c0-1.108.806-2.057 1.907-2.185a48.208 48.208 0 011.927-.184" />
          </svg>
          Copy
        </button>

        {/* Like Button */}
        <button
          onClick={handleLike}
          className={`action-button flex items-center gap-1 px-3 py-1.5 rounded-md transition-colors text-sm ${
            isLiked ? 'text-blue-600 bg-blue-50' : 'text-gray-600 hover:text-gray-800 hover:bg-gray-100'
          }`}
          title="Like"
        >
          <svg xmlns="http://www.w3.org/2000/svg" fill={isLiked ? "currentColor" : "none"} viewBox="0 0 24 24" strokeWidth="1.5" stroke="currentColor" className="w-4 h-4">
            <path strokeLinecap="round" strokeLinejoin="round" d="M6.633 10.5c.806 0 1.533-.446 2.031-1.08a9.041 9.041 0 012.861-2.4c.723-.384 1.35-.956 1.653-1.715a4.498 4.498 0 00.322-1.672V3a.75.75 0 01.75-.75A2.25 2.25 0 0116.5 4.5c0 1.152-.26 2.243-.723 3.218-.266.558.107 1.282.725 1.282h3.126c1.026 0 1.945.694 2.054 1.715.045.422.068.85.068 1.285a11.95 11.95 0 01-2.649 7.521c-.388.482-.987.729-1.605.729H13.48c-.483 0-.964-.078-1.423-.23l-3.114-1.04a4.501 4.501 0 00-1.423-.23H5.904M14.25 9h2.25M5.904 18.75c.083.205.173.405.27.602.398.83 1.169 1.398 2.02 1.398h.716c.83 0 1.598-.481 1.998-1.25a.739.739 0 00.109-.376c0-.621-.504-1.125-1.125-1.125H9.375c-.621 0-1.125.504-1.125 1.125v.375M5.904 18.75L7.5 16.5H5.904z" />
          </svg>
        </button>

        {/* Dislike Button */}
        <button
          onClick={handleDislike}
          className={`action-button flex items-center gap-1 px-3 py-1.5 rounded-md transition-colors text-sm ${
            isDisliked ? 'text-red-600 bg-red-50' : 'text-gray-600 hover:text-gray-800 hover:bg-gray-100'
          }`}
          title="Dislike"
        >
          <svg xmlns="http://www.w3.org/2000/svg" fill={isDisliked ? "currentColor" : "none"} viewBox="0 0 24 24" strokeWidth="1.5" stroke="currentColor" className="w-4 h-4 rotate-180">
            <path strokeLinecap="round" strokeLinejoin="round" d="M6.633 10.5c.806 0 1.533-.446 2.031-1.08a9.041 9.041 0 012.861-2.4c.723-.384 1.35-.956 1.653-1.715a4.498 4.498 0 00.322-1.672V3a.75.75 0 01.75-.75A2.25 2.25 0 0116.5 4.5c0 1.152-.26 2.243-.723 3.218-.266.558.107 1.282.725 1.282h3.126c1.026 0 1.945.694 2.054 1.715.045.422.068.85.068 1.285a11.95 11.95 0 01-2.649 7.521c-.388.482-.987.729-1.605.729H13.48c-.483 0-.964-.078-1.423-.23l-3.114-1.04a4.501 4.501 0 00-1.423-.23H5.904M14.25 9h2.25M5.904 18.75c.083.205.173.405.27.602.398.83 1.169 1.398 2.02 1.398h.716c.83 0 1.598-.481 1.998-1.25a.739.739 0 00.109-.376c0-.621-.504-1.125-1.125-1.125H9.375c-.621 0-1.125.504-1.125 1.125v.375M5.904 18.75L7.5 16.5H5.904z" />
          </svg>
        </button>
      </div>
    </div>
  );
};

// Fast Typewriter component with smart table handling
const TypewriterContent: React.FC<{
  content: string;
  speed?: number;
  onComplete?: () => void;
}> = ({ content, speed = 20, onComplete }) => {
  const [displayedContent, setDisplayedContent] = useState('');
  const [isComplete, setIsComplete] = useState(false);

  useEffect(() => {
    if (!content || content.trim() === '') {
      setIsComplete(true);
      onComplete?.();
      return;
    }

    // Reset state when content changes
    setDisplayedContent('');
    setIsComplete(false);

    // Split content into table and non-table sections
    const tableRegex = /<div class="overflow-x-auto[^>]*>.*?<\/table><\/div>/g;
    const sections: Array<{ type: 'table' | 'text'; content: string }> = [];
    let lastIndex = 0;
    let match;

    // Find all table sections
    while ((match = tableRegex.exec(content)) !== null) {
      // Add text before table
      if (match.index > lastIndex) {
        const textContent = content.slice(lastIndex, match.index);
        if (textContent.trim()) {
          sections.push({ type: 'text', content: textContent });
        }
      }

      // Add table as complete unit
      sections.push({ type: 'table', content: match[0] });
      lastIndex = match.index + match[0].length;
    }

    // Add remaining text after last table
    if (lastIndex < content.length) {
      const remainingContent = content.slice(lastIndex);
      if (remainingContent.trim()) {
        sections.push({ type: 'text', content: remainingContent });
      }
    }

    // If no tables found, treat entire content as text
    if (sections.length === 0) {
      sections.push({ type: 'text', content: content });
    }

    let currentSectionIndex = 0;
    let currentWordIndex = 0;
    let timeoutId: NodeJS.Timeout;
    let currentSectionWords: string[] = [];

    const streamContent = () => {
      if (currentSectionIndex >= sections.length) {
        // All sections complete
        setDisplayedContent(content);
        setIsComplete(true);
        setTimeout(() => onComplete?.(), 50);
        return;
      }

      const currentSection = sections[currentSectionIndex];

      if (currentSection.type === 'table') {
        // Add table immediately as complete unit
        const completedSections = sections.slice(0, currentSectionIndex + 1);
        const displayContent = completedSections.map(s => s.content).join('');
        setDisplayedContent(displayContent);

        currentSectionIndex++;
        currentWordIndex = 0;
        currentSectionWords = [];

        // Continue to next section after brief pause
        timeoutId = setTimeout(streamContent, speed);
        return;
      }

      // Handle text sections with typewriter effect
      if (currentSectionWords.length === 0) {
        currentSectionWords = currentSection.content.split(/(\s+)/).filter(word => word.length > 0);
      }

      if (currentWordIndex >= currentSectionWords.length) {
        // Current text section complete, move to next section
        currentSectionIndex++;
        currentWordIndex = 0;
        currentSectionWords = [];
        timeoutId = setTimeout(streamContent, speed);
        return;
      }

      // Stream words for current text section
      const wordsToAdd = Math.min(2, currentSectionWords.length - currentWordIndex);
      const newWords = currentSectionWords.slice(0, currentWordIndex + wordsToAdd);
      const newSectionContent = newWords.join('');

      // Build display content with completed sections + current partial section
      const completedSections = sections.slice(0, currentSectionIndex).map(s => s.content).join('');
      const partialCurrentSection = newSectionContent;
      setDisplayedContent(completedSections + partialCurrentSection);

      currentWordIndex += wordsToAdd;

      // Continue streaming
      timeoutId = setTimeout(streamContent, speed);
    };

    // Start streaming
    streamContent();

    // Safety timeout to ensure content completes
    const safetyTimeout = setTimeout(() => {
      setDisplayedContent(content);
      setIsComplete(true);
      onComplete?.();
    }, 15000); // Increased timeout for better animation

    // Cleanup function
    return () => {
      if (timeoutId) {
        clearTimeout(timeoutId);
      }
      clearTimeout(safetyTimeout);
    };
  }, [content, speed, onComplete]);

  return (
    <div
      className={`typewriter-content ${isComplete ? 'typewriter-complete' : ''}`}
      dangerouslySetInnerHTML={{ __html: displayedContent }}
    />
  );
};

const BotMessage: React.FC<{
  message: Message;
  onSuggestionClick: (suggestion: string) => void;
}> = ({ message, onSuggestionClick }) => {
  const response = message.response;
  const isWelcomeMessage = message.id === 1 && message.text === "Hello! I am your AI partner, Husqy. How can I help you today?";
  // For existing messages (more than 1 second old), skip typewriter effect
  const isOldMessage = Date.now() - message.timestamp.getTime() > 1000;
  const [showAdditionalContent, setShowAdditionalContent] = useState(isWelcomeMessage || isOldMessage);
  const [skipTypewriter, setSkipTypewriter] = useState(false);

  const handleTypewriterComplete = () => {
    // Immediately show additional content for faster UX
    setShowAdditionalContent(true);
  };

  const handleClickToComplete = () => {
    setSkipTypewriter(true);
    setShowAdditionalContent(true);
    // Force immediate completion of typewriter content
    setTimeout(() => {
      const typewriterElement = document.querySelector('.typewriter-content');
      if (typewriterElement) {
        typewriterElement.classList.add('typewriter-complete');
      }
    }, 50);
  };

  // Security-focused HTML cleanup - preserve markdown formatting
  const cleanupHTML = (html: string): string => {
    // Only remove potentially dangerous elements while preserving markdown formatting
    return html
      .replace(/<script[^>]*>.*?<\/script>/gi, '')
      .replace(/<style[^>]*>.*?<\/style>/gi, '')
      .replace(/<iframe[^>]*>.*?<\/iframe>/gi, '')
      .replace(/javascript:/gi, '')
      .replace(/on\w+\s*=/gi, '')
      // Remove empty paragraphs only
      .replace(/<p>\s*<\/p>/g, '')
      .trim();
  };

  // Process markdown with proper error handling
  const processedHTML = message.text ? (() => {
    try {
      // First process tables only (not icons yet)
      const tablesProcessed = renderTables(message.text, response?.tables || []);
      // Then parse markdown (this handles email links properly)
      const htmlContent = marked.parse(tablesProcessed) as string;
      // Finally process icons in the HTML and apply security cleanup
      const iconsProcessed = renderIcons(htmlContent);
      return cleanupHTML(iconsProcessed);
    } catch (error) {
      console.error('Markdown parsing error:', error);
      // Fallback to basic HTML escaping if markdown fails
      return message.text
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#x27;');
    }
  })() : '';

  return (
    <div className="flex items-start justify-center">
      <div className="max-w-3xl w-full">

        {/* Related Content Card Carousel - Show FIRST for all messages */}
        {response?.related_content && response.related_content.length > 0 && (
          <RelatedContentCarousel items={response.related_content} />
        )}

        {/* Main Answer with Fast Typewriter Effect */}
        {message.text && (
          <div
            className={`p-4 rounded-xl prose text-gray-800 chat-message-content ${!isWelcomeMessage && !isOldMessage && !skipTypewriter ? 'cursor-pointer' : ''}`}
            onClick={!isWelcomeMessage && !isOldMessage && !skipTypewriter ? handleClickToComplete : undefined}
            title={!isWelcomeMessage && !isOldMessage && !skipTypewriter ? "Click to show full response instantly" : undefined}
          >
            {isWelcomeMessage || isOldMessage || skipTypewriter ? (
              <div dangerouslySetInnerHTML={{ __html: processedHTML }} />
            ) : (
              <TypewriterContent
                content={processedHTML}
                speed={30}
                onComplete={handleTypewriterComplete}
              />
            )}
          </div>
        )}

        {/* Additional Content - Show after typewriter completes */}
        {showAdditionalContent && (
          <div className={!isOldMessage && !isWelcomeMessage ? 'additional-content' : ''}>
            {/* Action Buttons - Hide for welcome message */}
            {message.text && !isWelcomeMessage && (
              <MessageActions message={message} />
            )}

            {/* File Links */}
            {response?.file_links && response.file_links.length > 0 && (
              <FileLinksSection files={response.file_links} />
            )}

            {/* Suggested Questions */}
            {response?.recommendations && response.recommendations.length > 0 && (
              <SuggestionsSection
                suggestions={response.recommendations}
                onSuggestionClick={onSuggestionClick}
              />
            )}
          </div>
        )}
      </div>
    </div>
  );
};

const LoadingMessage: React.FC = () => {
  return (
    <div className="flex justify-start">
      <div className="rounded-xl rounded-bl-none p-4 shadow-md max-w-sm bg-white">
        <div className="flex items-center space-x-2">
          <div className="flex space-x-1">
            <div className="w-2 h-2 bg-blue-500 rounded-full animate-bounce" style={{animationDelay: '0ms'}}></div>
            <div className="w-2 h-2 bg-blue-500 rounded-full animate-bounce" style={{animationDelay: '150ms'}}></div>
            <div className="w-2 h-2 bg-blue-500 rounded-full animate-bounce" style={{animationDelay: '300ms'}}></div>
          </div>
          <span className="text-xs text-gray-500 ml-2">Husqy is typing...</span>
        </div>
      </div>
    </div>
  );
};

const RelatedContentCarousel: React.FC<{ items: RelatedContent[] }> = ({ items }) => {
  const [currentIndex, setCurrentIndex] = useState(0);

  const scrollPrev = () => {
    setCurrentIndex(Math.max(0, currentIndex - 1));
  };

  const scrollNext = () => {
    setCurrentIndex(Math.min(items.length - 1, currentIndex + 1));
  };

  useEffect(() => {
    const container = document.querySelector('.card-carousel-container');
    if (container) {
      const itemWidth = (container.children[0] as HTMLElement)?.offsetWidth + 16;
      container.scrollLeft = currentIndex * itemWidth;
    }
  }, [currentIndex]);

  return (
    <div className="w-full mb-6">
      <h5 className="font-semibold text-gray-800 mb-2 px-4">Related content</h5>
      <div className="card-carousel relative w-full flex items-center justify-center gap-2">
        <button 
          onClick={scrollPrev}
          className="card-carousel-prev bg-gray-200 text-gray-600 p-2 rounded-full hover:bg-gray-300 transition-colors duration-200 focus:outline-none">
          <svg xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" strokeWidth="2" stroke="currentColor" className="w-6 h-6">
            <path strokeLinecap="round" strokeLinejoin="round" d="M15.75 19.5L8.25 12l7.5-7.5" />
          </svg>
        </button>
        <div className="card-carousel-container mx-auto max-w-full flex-1">
          {items.map((item, index) => (
            <div key={index} className="card-carousel-item flex-shrink-0 p-4 bg-white rounded-lg border border-gray-200 shadow-sm flex flex-col space-y-2">
              <span className="text-xs text-gray-500 font-medium">
                {new URL(item.url).hostname.replace('www.', '')}
              </span>
              <ImageWithFallback
                src={item.image}
                alt={item.title}
                className="w-full h-20 object-cover rounded-md mb-2"
                fallbackSrc="https://hutechsolutions.com/wp-content/uploads/2024/08/hutech-logo-1.svg"
                fallbackAlt="Hutech Solutions"
              />
              <h5 className="text-sm font-medium text-gray-800 line-clamp-2">{item.title}</h5>
              {item.url && (
                <a 
                  href={item.url} 
                  target="_blank" 
                  rel="noopener noreferrer"
                  className="text-gray-600 hover:text-gray-800 hover:underline text-xs flex items-center">
                  Learn more
                  <svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4 ml-1" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                    <path strokeLinecap="round" strokeLinejoin="round" strokeWidth="2" d="M10 6H6a2 2 0 00-2 2v10a2 2 0 002 2h10a2 2 0 002-2v-4m-6-6l6 6m0 0V8m0 4h-4" />
                  </svg>
                </a>
              )}
            </div>
          ))}
        </div>
        <button 
          onClick={scrollNext}
          className="card-carousel-next bg-gray-200 text-gray-600 p-2 rounded-full hover:bg-gray-300 transition-colors duration-200 focus:outline-none">
          <svg xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" strokeWidth="2" stroke="currentColor" className="w-6 h-6">
            <path strokeLinecap="round" strokeLinejoin="round" d="M8.25 4.5l7.5 7.5-7.5 7.5" />
          </svg>
        </button>
      </div>
    </div>
  );
};

const FileLinksSection: React.FC<{ files: FileLink[] }> = ({ files }) => {
  return (
    <div className="mt-6">
      <h5 className="font-semibold text-gray-800 mb-2 px-4">Files</h5>
      {files.map((file, index) => (
        <a 
          key={index}
          href={file.url} 
          target="_blank" 
          rel="noopener noreferrer"
          className="flex items-center gap-2 p-3 my-1 rounded-lg hover:bg-gray-100 transition-colors duration-200">
          <svg xmlns="http://www.w3.org/2000/svg" className="h-5 w-5 text-gray-500" viewBox="0 0 20 20" fill="currentColor">
            <path d="M4 4a2 2 0 00-2 2v10a2 2 0 002 2h12a2 2 0 002-2V8a2 2 0 00-2-2h-5L9 4H4z" />
          </svg>
          <span className="text-sm font-medium text-gray-700">{file.title}</span>
        </a>
      ))}
    </div>
  );
};

const SuggestionsSection: React.FC<{ 
  suggestions: string[]; 
  onSuggestionClick: (suggestion: string) => void;
}> = ({ suggestions, onSuggestionClick }) => {
  return (
    <div className="mt-6">
      <h5 className="font-semibold text-gray-800 mb-2 px-4">Suggested Questions</h5>
      {suggestions.map((suggestion, index) => (
        <button
          key={index}
          onClick={() => onSuggestionClick(suggestion)}
          className="suggestion-button flex items-center justify-between w-full text-left p-4 my-2 bg-gray-50 rounded-lg border border-gray-200 text-sm text-gray-700 shadow-sm hover:bg-gray-100">
          <span>{suggestion}</span>
          <svg xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" strokeWidth="2" stroke="currentColor" className="w-4 h-4 text-gray-400">
            <path strokeLinecap="round" strokeLinejoin="round" d="M12 4.5v15m7.5-7.5h-15" />
          </svg>
        </button>
      ))}
    </div>
  );
};

// Utility functions
const renderTables = (answer: string, tables: Table[]): string => {
  if (!tables || tables.length === 0) {
    return answer;
  }

  let processedAnswer = answer;
  tables.forEach(table => {
    const placeholder = `[TABLE:${table.title}]`;
    if (processedAnswer.includes(placeholder)) {
      // Enhanced table HTML with better styling and accessibility
      let tableHtml = `<div class="overflow-x-auto my-6 border border-gray-200 rounded-lg shadow-sm">`;
      tableHtml += `<table class="min-w-full divide-y divide-gray-200">`;

      // Hide caption/title as requested by user

      // Enhanced headers with better styling
      if (table.headers && table.headers.length > 0) {
        tableHtml += `<thead class="bg-gray-50">`;
        tableHtml += `<tr>`;
        table.headers.forEach(header => {
          tableHtml += `<th scope="col" class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">${escapeHtml(header)}</th>`;
        });
        tableHtml += `</tr></thead>`;
      }

      // Enhanced table body with better styling
      tableHtml += `<tbody class="bg-white divide-y divide-gray-200">`;
      table.rows.forEach((row, rowIndex) => {
        tableHtml += `<tr class="${rowIndex % 2 === 0 ? 'bg-white' : 'bg-gray-50'} hover:bg-gray-100 transition-colors">`;
        row.forEach(cell => {
          tableHtml += `<td class="px-6 py-4 text-sm text-gray-900" style="white-space: normal; word-wrap: break-word;">${escapeHtml(cell)}</td>`;
        });
        tableHtml += `</tr>`;
      });
      tableHtml += `</tbody>`;
      tableHtml += `</table></div>`;

      processedAnswer = processedAnswer.replace(placeholder, tableHtml);
    }
  });

  return processedAnswer;
};

const getIconSVG = (iconName: string): string => {
  const icons: { [key: string]: string } = {
    location: `<svg xmlns="http://www.w3.org/2000/svg" class="inline-block w-5 h-5" viewBox="0 0 24 24"><path fill="currentColor" d="M12 2C8.13 2 5 5.13 5 9c0 5.25 7 13 7 13s7-7.75 7-13c0-3.87-3.13-7-7-7zm0 9.5c-1.38 0-2.5-1.12-2.5-2.5S10.62 6.5 12 6.5s2.5 1.12 2.5 2.5S13.38 11.5 12 11.5z"/></svg>`,
    phone: `<svg xmlns="http://www.w3.org/2000/svg" class="inline-block w-5 h-5" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M2 6.5c1.5-2 4-3 6.5-2l2 2a1 1 0 010 1.4L9 10a12 12 0 005 5l2.1-1.5a1 1 0 011.4 0l2 2c1 2.5 0 5-2 6.5-.6.4-1.4.5-2.1.2C10.2 20.5 3.5 13.8 1.8 6.6c-.3-.7-.2-1.5.2-2.1z"/></svg>`,
    mobile: `<svg xmlns="http://www.w3.org/2000/svg" class="inline-block w-5 h-5" viewBox="0 0 24 24"><path fill="currentColor" d="M15.5 1h-7a.5.5 0 00-.5.5v21a.5.5 0 00.5.5h7a.5.5 0 00.5-.5V1.5a.5.5 0 00-.5-.5zM12 22a1 1 0 110-2 1 1 0 010 2z"/></svg>`,
    email: `<svg xmlns="http://www.w3.org/2000/svg" class="inline-block w-5 h-5" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M3 5h18a2 2 0 012 2v10a2 2 0 01-2 2H3a2 2 0 01-2-2V7a2 2 0 012-2z" /><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M3 7l9 6 9-6" /></svg>`
  };
  return icons[iconName] || '';
};

const renderIcons = (html: string): string => {
  // Replace [ICON:name] patterns in HTML content
  return html.replace(/\[ICON:(.*?)\]/g, (match, iconName) => {
    const iconSVG = getIconSVG(iconName.trim());
    return iconSVG ? `<span class="inline-block align-middle">${iconSVG}</span>` : '';
  });
};

// Removed preprocessResponse function - let marked handle markdown parsing naturally

export default App;
