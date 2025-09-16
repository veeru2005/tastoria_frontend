"use client";

import Link from "next/link";
import Image from "next/image";
import { Facebook, Instagram } from "lucide-react";
const LINKS = [
  { title: "Menu", href: "/menu-page" },
  { title: "About Us", href: "#about" },
  { title: "Contact", href: "#contact" },
];

const SOCIAL_LINKS = [
  {
    title: "Facebook",
    icon: Facebook,
    href: "https://facebook.com/paradisecafe",
  },
  {
    title: "Instagram",
    icon: Instagram,
    href: "https://www.instagram.com/tastoria_cafe_mh22",
  },
];

export function Footer() {
  const currentYear = new Date().getFullYear();

  return (
    <footer className="relative w-full bg-gradient-to-br from-blue-50 via-white to-amber-50 px-4 sm:px-12 py-8 sm:py-12 border-t border-gray-200">

      <div className="max-w-7xl mx-0 md:mx-auto grid grid-cols-1 sm:grid-cols-2 md:grid-cols-12 gap-6 sm:gap-8 items-start justify-items-start">
        {/* Logo Section */}
        <div className="col-span-1 md:col-span-3 flex flex-col items-start text-left">
          <div className="w-full max-w-[160px] mb-3 overflow-hidden flex-shrink-0 mx-0">
            <Image
              src="/image/Tastoria.webp"
              alt="Tastoria Cafe Logo"
              width={160}
              height={60}
              className="block w-full h-auto"
              sizes="(max-width: 640px) 140px, 160px"
              style={{ objectFit: 'contain' }}
            />
          </div>

          {/* Visible brand name under the logo on mobile and below on desktop */}
          <h6 className="mt-2 text-lg font-semibold text-gray-800">Tastoria Cafe</h6>

          <p className="text-gray-600 text-sm leading-relaxed max-w-full sm:max-w-[260px] mt-1">
            Bringing flavors to life, one bite at a time.
          </p>
        </div>

        {/* Navigation Links */}
        <div className="col-span-1 md:col-span-4 mt-4 md:mt-0 flex flex-col items-start text-left">
          <h6 className="mb-3 text-gray-800 font-semibold">Quick Links</h6>
          <ul className="space-y-2">
            {LINKS.map((link, idx) => (
              <li key={idx}>
                <Link
                  href={link.href}
                  className="text-gray-600 hover:text-amber-600 transition"
                >
                  {link.title}
                </Link>
              </li>
            ))}
          </ul>
        </div>

        {/* Spacer on small screens to keep layout balanced */}
        <div className="hidden md:block md:col-span-1" />

        {/* Social Links */}
        <div className="col-span-1 md:col-span-4 mt-4 md:mt-0 flex flex-col items-start text-left">
          <h6 className="mb-3 text-gray-800 font-semibold">Follow Us</h6>
          <div className="flex space-x-3 justify-start">
            {SOCIAL_LINKS.map((social, idx) => (
              <a
                key={idx}
                href={social.href}
                target="_blank"
                rel="noopener noreferrer"
                aria-label={social.title}
                className="flex items-center justify-center w-9 h-9 sm:w-8 sm:h-8 text-gray-600 hover:text-amber-600 transition bg-white/50 rounded-md"
              >
                <social.icon className="w-5 h-5 shrink-0"/>

              </a>
            ))}
          </div>
        </div>
      </div>

      {/* Bottom Bar */}
      <div className="mt-8 sm:mt-12 border-t border-gray-200 pt-5 sm:pt-6 text-left md:text-center">
        <p className="text-gray-500 text-sm">
          © {currentYear} Tastoria Cafe. All rights reserved.
          <br />
          Developed by Tastoria
        </p>
      </div>
    </footer>
  );
}

export default Footer;
