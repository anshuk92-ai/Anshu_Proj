const paths = {
  skill:
    "Start with a digital product or evergreen course. Package one outcome buyers already pay for, then automate checkout and delivery.",
  code: "Ship a micro-SaaS aimed at one niche workflow. Charge monthly, instrument usage, and let retention do overnight work.",
  writing:
    "Build a content site around buyer-intent topics. Publish consistently, then layer affiliate offers once pages start ranking.",
  capital:
    "Deploy into managed rentals or a diversified dividend and cash-flow portfolio. Prioritize operators and risk controls over DIY hustle.",
  design:
    "Launch print-on-demand or licensing catalogs. Design a tight collection, test demand fast, and outsource fulfillment.",
};

const header = document.querySelector(".site-header");
const form = document.getElementById("path-form");
const result = document.getElementById("path-result");
const leverage = document.getElementById("leverage");

const onScroll = () => {
  if (!header) return;
  header.classList.toggle("is-scrolled", window.scrollY > 12);
};

onScroll();
window.addEventListener("scroll", onScroll, { passive: true });

if (form && result && leverage) {
  form.addEventListener("submit", (event) => {
    event.preventDefault();
    const value = leverage.value;
    const message = paths[value];
    if (!message) return;
    result.hidden = false;
    result.textContent = message;
  });
}

const reveals = document.querySelectorAll(".reveal");

if ("IntersectionObserver" in window) {
  const observer = new IntersectionObserver(
    (entries) => {
      entries.forEach((entry) => {
        if (entry.isIntersecting) {
          entry.target.classList.add("is-visible");
          observer.unobserve(entry.target);
        }
      });
    },
    { threshold: 0.18, rootMargin: "0px 0px -8% 0px" }
  );

  reveals.forEach((el) => observer.observe(el));
} else {
  reveals.forEach((el) => el.classList.add("is-visible"));
}
