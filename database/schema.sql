-- bbc – database script for MySQL / MariaDB
-- Made by Web Maker on 2026-12-09. Run it once to create the tables.

CREATE DATABASE IF NOT EXISTS `bbc` CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci;
USE `bbc`;

-- Form "Contact us" (page: Home, Contact)
CREATE TABLE IF NOT EXISTS `form_contact_us` (
  `id` INT AUTO_INCREMENT PRIMARY KEY,
  `submitted_at` DATETIME DEFAULT CURRENT_TIMESTAMP,
  `page_name` VARCHAR(255),
  `your_name` VARCHAR(255),
  `your_email` VARCHAR(190),
  `message` TEXT,
  `new_field` VARCHAR(255),
  `extra_json` TEXT
);

-- Answers of any form that has no table of its own
CREATE TABLE IF NOT EXISTS `form_other` (
  `id` INT AUTO_INCREMENT PRIMARY KEY,
  `submitted_at` DATETIME DEFAULT CURRENT_TIMESTAMP,
  `form_name` VARCHAR(255),
  `page_name` VARCHAR(255),
  `data_json` TEXT
);

-- Login system: users, admin secret code and password-reset requests
CREATE TABLE IF NOT EXISTS `users` (
  `id` INT AUTO_INCREMENT PRIMARY KEY,
  `name` VARCHAR(255),
  `email` VARCHAR(190) NOT NULL UNIQUE,
  `role` VARCHAR(10) NOT NULL DEFAULT 'user',
  `password_hash` VARCHAR(255) NOT NULL,
  `salt` VARCHAR(255) NOT NULL,
  `created_at` DATETIME DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS `admin_codes` (
  `id` INT AUTO_INCREMENT PRIMARY KEY,
  `code` VARCHAR(255) NOT NULL
);

CREATE TABLE IF NOT EXISTS `reset_requests` (
  `id` INT AUTO_INCREMENT PRIMARY KEY,
  `email` VARCHAR(190) NOT NULL,
  `code` VARCHAR(255) NOT NULL,
  `created_at` DATETIME DEFAULT CURRENT_TIMESTAMP,
  `expires_at` DATETIME,
  `wrong_tries` INT NOT NULL DEFAULT 0
);

-- Passwords are never stored as text: password_hash = scrypt(password, salt), 32 bytes in hex (the same format the helper server uses).

-- Admin accounts added in Web Maker (Site settings > Add admin). They are created when you run this script – no Admin register page needed.
INSERT IGNORE INTO `users` (`name`, `email`, `role`, `password_hash`, `salt`) VALUES ('chirana', 'chiranaepa2@gmail.com', 'admin', 'd38df6aa8cba5fb90cb8c0fe9a252510a513751c5393a4091bf42ee0da9c79f1', 'da469f3a9baa4eee3b720470ee8c45ba');

