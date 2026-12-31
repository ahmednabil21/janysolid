CREATE DATABASE IF NOT EXISTS mastercard_subscriptions
  CHARACTER SET utf8mb4
  COLLATE utf8mb4_unicode_ci;

USE mastercard_subscriptions;

CREATE TABLE IF NOT EXISTS subscriptions (
  id INT NOT NULL AUTO_INCREMENT,
  subscriber_name VARCHAR(150) NOT NULL,
  amount VARCHAR(64) NULL,
  transaction_id VARCHAR(64) NULL,
  sender_name VARCHAR(255) NULL,
  merchant_name VARCHAR(255) NULL,
  transfer_date VARCHAR(64) NULL,
  transfer_time VARCHAR(64) NULL,
  image_filename VARCHAR(64) NOT NULL,
  ocr_text MEDIUMTEXT NULL,
  created_at VARCHAR(32) NOT NULL,
  PRIMARY KEY (id),
  KEY idx_subscriptions_created_at (created_at)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE IF NOT EXISTS expenses (
  id INT NOT NULL AUTO_INCREMENT,
  amount VARCHAR(64) NOT NULL,
  recipient_name VARCHAR(255) NOT NULL,
  reason VARCHAR(500) NOT NULL,
  expense_date VARCHAR(32) NOT NULL,
  created_at VARCHAR(32) NOT NULL,
  PRIMARY KEY (id),
  KEY idx_expenses_expense_date (expense_date)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;
