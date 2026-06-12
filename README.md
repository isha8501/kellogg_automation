# Kellogg Operations & Supply Chain Automation Script

## Overview

This repository contains Python automation tools I built during my internship to reduce repetitive manual work in entering logistics data. The goal of these scripts is to pull operational data from internal web tools, cleanly organize the numbers, and update Excel workbooks that are used for daily tracking and reporting.

The first project focuses on automating billing number entry for inbound and outbound activity. Instead of manually checking the Toolbox website and copying values into the master Accessorial spreadsheet, the script opens the site, navigates to the right report, extracts the needed shipment and receipt numbers, and writes them into the correct cells in Excel.

## Repository Structure

* **/billing_automation**: An automated script utilizing Playwright and OpenPyXL to extract inbound/outbound shipment counts and map them into the correct columns on the Inputs tab. The script uses Playwright to interact with the Toolbox website and OpenPyXL to update the master Accessorial Excel workbook. 

* (Future operational automation projects will be added in separate sub-directories here)

## Tech Stack

* **Python 3.9**: Main scripting language used for automation logic

* **Playwright**: Used to open and control the browser, navigate the internal website, select filters, submit reports, and read data from dynamic tables.

* **Asyncio**: Helps manage the browser automation and wait for pages/data to load properly.

* **OpenPyXL**: Used to read and update Excel workbooks, find the correct date row, and write values into specific cells.