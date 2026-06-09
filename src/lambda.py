#!/usr/bin/env python
# -*- coding: utf-8 -*-

# Copyright 2018 Amazon.com, Inc. or its affiliates. All Rights Reserved.
# 
# Permission is hereby granted, free of charge, to any person obtaining a copy of this
# software and associated documentation files (the "Software"), to deal in the Software
# without restriction, including without limitation the rights to use, copy, modify,
# merge, publish, distribute, sublicense, and/or sell copies of the Software, and to
# permit persons to whom the Software is furnished to do so.
# 
# THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR IMPLIED,
# INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY, FITNESS FOR A
# PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE AUTHORS OR COPYRIGHT
# HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER LIABILITY, WHETHER IN AN ACTION
# OF CONTRACT, TORT OR OTHERWISE, ARISING FROM, OUT OF OR IN CONNECTION WITH THE
# SOFTWARE OR THE USE OR OTHER DEALINGS IN THE SOFTWARE.

"""
AWS Cost Explorer Report Generator (Lambda Function)

This Lambda function generates a comprehensive Excel report from the AWS Cost
Explorer API, providing month-over-month cost visibility across an AWS Organization.

Trigger:
    - CloudWatch Events scheduled rule (e.g., daily or weekly cron)
    - Manual invocation via Lambda console or AWS CLI

Outputs:
    - An Excel (.xlsx) file containing multiple tabs with cost data and charts
    - Uploaded to an S3 bucket (if S3_BUCKET is configured)
    - Emailed as an attachment via SES (if SES_SEND is configured)

Environment Variables:
    SES_REGION      - AWS region for SES email sending. Default: "us-east-1".
    ACCOUNT_LABEL   - Which account attribute to use as the display name in reports.
                      Options: "Email", "Name", "Id". Default: "Email".
    CURRENT_MONTH   - Set to "true" to include the current (incomplete) month in
                      reports. Default: false (reports end at the 1st of current month).
    LAST_MONTH_ONLY - Set to any value to only report on the previous month instead
                      of the full 12-month history.
    INC_SUPPORT     - Set to "true" to include AWS Support charges in reports.
                      Default: false (excluded because Enterprise Support billing
                      is finalized later in the month and skews cost trends).
    INC_TAX         - Set to "false" to exclude tax line items from reports.
                      Default: true (taxes are included).
    TAG_VALUE_FILTER - A search string to filter tag values when TAG_KEY is set.
                      Default: "*" (matches all tag values).
    TAG_KEY         - A Cost Allocation Tag key to use for filtering results.
                      If set, only resources matching this tag are included.
    S3_BUCKET       - S3 bucket name to upload the generated Excel report to.
                      If not set, S3 upload is skipped.
    SES_SEND        - Comma-separated list of email addresses to send the report to.
                      If not set, email sending is skipped.
    SES_FROM        - The "From" email address for SES. Required if SES_SEND is set.
    COST_TAGS       - Comma-separated list of Cost Allocation Tag keys to generate
                      per-tag breakdown reports (e.g., "Environment,Project,Team").
"""

from __future__ import print_function

__author__ = "David Faulkner"
__version__ = "0.1.3"
__license__ = "MIT No Attribution"

import os
import sys
# Required to load modules from vendored subfolder (for clean development env)
sys.path.append(os.path.join(os.path.dirname(os.path.realpath(__file__)), "./vendored"))

import boto3
import datetime
import logging
import pandas as pd
#For date
from dateutil.relativedelta import relativedelta
#For email
from email.mime.application import MIMEApplication
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.utils import COMMASPACE, formatdate

# =============================================================================
# GLOBALS - Configuration loaded from environment variables at module import time.
# These are evaluated once when the Lambda container starts (cold start) and
# persist across warm invocations of the same container.
# =============================================================================

# SES_REGION: The AWS region where SES is configured. SES requires explicit region
# because not all regions support SES. Defaults to us-east-1 (most common SES region).
SES_REGION = os.environ.get('SES_REGION')
if not SES_REGION:
    SES_REGION="us-east-1"

# ACCOUNT_LABEL: Controls how linked accounts appear in reports.
# "Email" shows account email, "Name" shows account name, "Id" shows account number.
# Default: "Email" because it is the most recognizable identifier across organizations.
ACCOUNT_LABEL = os.environ.get('ACCOUNT_LABEL')
if not ACCOUNT_LABEL:
    ACCOUNT_LABEL = 'Email'

# CURRENT_MONTH: When true, includes partial data for the current (incomplete) month.
# Default: false, because partial month data can be misleading in trend analysis.
CURRENT_MONTH = os.environ.get('CURRENT_MONTH')
if CURRENT_MONTH == "true":
    CURRENT_MONTH = True
else:
    CURRENT_MONTH = False

# LAST_MONTH_ONLY: When set to any truthy value, restricts reports to only the
# previous month instead of the default 12-month history. Useful for focused reports.
LAST_MONTH_ONLY = os.environ.get("LAST_MONTH_ONLY")

# INC_SUPPORT: Whether to include AWS Support charges in cost reports.
# Default: false (excluded) because Enterprise Support billing is finalized later
# in the month, so including it in daily/weekly reports skews cost trends and
# makes month-over-month comparisons unreliable until the month closes.
INC_SUPPORT = os.environ.get('INC_SUPPORT')
if INC_SUPPORT == "true":
    INC_SUPPORT = True
else:
    INC_SUPPORT = False

# INC_TAX: Whether to include Tax line items in cost reports.
# Default: true. Tax is included by default since it represents actual spend.
# Set to "false" to see pre-tax costs only.
INC_TAX = os.environ.get('INC_TAX')
if INC_TAX == "false":
    INC_TAX = False
else:
    INC_TAX = True

# TAG_VALUE_FILTER: Search string for filtering tag values when TAG_KEY is set.
# Default: "*" (wildcard, matches all values for the given tag key).
TAG_VALUE_FILTER = os.environ.get('TAG_VALUE_FILTER') or '*'

# TAG_KEY: A Cost Allocation Tag key to filter by. When set, the Cost Explorer
# query will only return costs for resources tagged with this key.
# Example: "Environment" or "Project"
TAG_KEY = os.environ.get('TAG_KEY')

class CostExplorer:
    """AWS Cost Explorer report generator.

    This class encapsulates the logic for querying the AWS Cost Explorer API,
    transforming the results into pandas DataFrames, and outputting them as an
    Excel workbook with charts.

    Lifecycle:
        1. Instantiate: Sets up date ranges and fetches account names.
        2. Add reports: Call addReport() and/or addRiReport() multiple times to
           queue up different cost views (by service, account, region, tags, etc.).
        3. Generate output: Call generateExcel() to write all queued reports into
           a single Excel file, optionally uploading to S3 and emailing via SES.

    Key Attributes:
        self.reports (list): Accumulated report dicts, each with keys:
            - 'Name' (str): Tab/sheet name in Excel
            - 'Data' (DataFrame): The cost data (rows=categories, columns=months)
            - 'Type' (str): 'chart' or 'table' (controls whether a chart is added)
        self.client: boto3 Cost Explorer client (us-east-1 region)
        self.start (date): Start of the reporting period (1st of month, 12 months ago)
        self.end (date): End of the reporting period (1st of current month, or today)
        self.accounts (dict): Mapping of AWS account IDs to account metadata dicts,
            used to replace account IDs with friendly names in reports.

    Date Ranges:
        Reports cover the last 12 months by default. The start/end dates are always
        set to the 1st of a month to align with Cost Explorer's MONTHLY granularity.
        RI (Reserved Instance) reports use slightly different date ranges because
        utilization savings data requires at least 6 months of history.

    Example:
        >>> costexplorer = CostExplorer()
        >>> costexplorer.addReport(GroupBy=[{"Type": "DIMENSION","Key": "SERVICE"}])
        >>> costexplorer.generateExcel()
    """    
    def __init__(self, CurrentMonth=False):
        """Initialize CostExplorer with date ranges and account information.

        Sets up the time window for reports and fetches AWS Organization account
        names for human-readable labels in the output.

        Args:
            CurrentMonth (bool): If True, include the current (partial) month in
                reports. This overrides the CURRENT_MONTH env var if set to True.

        Date Variables:
            self.end: Report end date. Normally the 1st of the current month
                (exclusive upper bound), meaning last month is the final complete month.
                If CurrentMonth is True, set to today to include partial current month.
            self.riend: RI (Reserved Instance) report end date. Always set to today
                because RI coverage/utilization can be reported up to the current day.
            self.start: Report start date. The 1st day of the month 12 months ago
                (or 1 month ago if LAST_MONTH_ONLY is set). This gives a full year
                of monthly data for trend analysis.
            self.ristart: RI report start date. The 1st day of the month 11 months
                ago. Slightly shorter than main reports to stay within API limits.
            self.sixmonth: 6-month start date (1st of month, 6 months ago). Used for
                RI utilization/savings reports because the savings calculation in the
                API requires a minimum history window to produce meaningful values.
        """
        #Array of reports ready to be output to Excel.
        self.reports = []
        self.client = boto3.client('ce', region_name='us-east-1')
        self.end = datetime.date.today().replace(day=1)
        self.riend = datetime.date.today()
        if CurrentMonth or CURRENT_MONTH:
            self.end = self.riend

        if LAST_MONTH_ONLY:
            self.start = (datetime.date.today() - relativedelta(months=+1)).replace(day=1) #1st day of month a month ago
        else:
            # Default is last 12 months
            self.start = (datetime.date.today() - relativedelta(months=+12)).replace(day=1) #1st day of month 12 months ago
    
        self.ristart = (datetime.date.today() - relativedelta(months=+11)).replace(day=1) #1st day of month 11 months ago
        self.sixmonth = (datetime.date.today() - relativedelta(months=+6)).replace(day=1) #1st day of month 6 months ago, so RI util has savings values
        try:
            self.accounts = self.getAccounts()
        except:
            logging.exception("Getting Account names failed")
            self.accounts = {}
        
    def getAccounts(self):
        """Fetch all AWS Organization account names for friendly display in reports.

        Queries the AWS Organizations API to get a list of all accounts in the
        organization. This allows the report to display human-readable account
        names (or emails) instead of raw 12-digit account IDs.

        Uses pagination to handle organizations with many accounts (the API
        returns results in pages).

        Returns:
            dict: A dictionary keyed by account ID (str), where each value is the
                full account metadata dict from the Organizations API, containing
                fields like 'Id', 'Name', 'Email', 'Status', etc.

        Raises:
            Exception: If the caller does not have organizations:ListAccounts
                permission or is not in an AWS Organization. The caller catches
                this and falls back to an empty dict (accounts display as IDs).
        """
        accounts = {}
        client = boto3.client('organizations', region_name='us-east-1')
        paginator = client.get_paginator('list_accounts')
        response_iterator = paginator.paginate()
        for response in response_iterator:
            for acc in response['Accounts']:
                accounts[acc['Id']] = acc
        return accounts
    
    def addRiReport(self, Name='RICoverage', Savings=False, PaymentOption='PARTIAL_UPFRONT', Service='Amazon Elastic Compute Cloud - Compute'):
        """Add a Reserved Instance (RI) report to the report queue.

        Generates one of three types of RI reports by querying the Cost Explorer
        reservation APIs, transforms the response into a DataFrame, and appends
        it to self.reports for later Excel output.

        Report Types:
            RICoverage: Shows the percentage of instance-hours covered by RIs each
                month (over 11 months). Helps track whether RI coverage is increasing.
            RIUtilization / RIUtilizationSavings: Shows either the utilization
                percentage or dollar savings from RIs each month (over 6 months).
                The 6-month window is used because the savings calculation needs
                sufficient history to be meaningful.
            RIRecommendation: Provides purchase recommendations based on the last
                60 days of usage. Shows instance types, quantities, estimated savings,
                break-even periods, and costs. Output as a table (not a chart).

        Args:
            Name (str): Report name, determines report type and Excel tab name.
                Must be one of: 'RICoverage', 'RIUtilization', 'RIUtilizationSavings',
                'RIRecommendation'.
            Savings (bool): If True and Name is 'RIUtilizationSavings', report shows
                dollar savings instead of utilization percentage.
            PaymentOption (str): RI payment option for recommendations. One of:
                'NO_UPFRONT', 'PARTIAL_UPFRONT', 'ALL_UPFRONT'.
            Service (str): AWS service for RI recommendations (e.g.,
                'Amazon Elastic Compute Cloud - Compute',
                'Amazon Relational Database Service').

        Returns:
            None. Appends a report dict to self.reports.
        """
        type = 'chart' #other option table

        # --- RICoverage: Monthly RI coverage percentage over 11 months ---
        if Name == "RICoverage":
            results = []
            response = self.client.get_reservation_coverage(
                TimePeriod={
                    'Start': self.ristart.isoformat(),
                    'End': self.riend.isoformat()
                },
                Granularity='MONTHLY'
            )
            results.extend(response['CoveragesByTime'])
            # Handle pagination - API may return results across multiple pages
            while 'nextToken' in response:
                nextToken = response['nextToken']
                response = self.client.get_reservation_coverage(
                    TimePeriod={
                        'Start': self.ristart.isoformat(),
                        'End': self.riend.isoformat()
                    },
                    Granularity='MONTHLY',
                    NextPageToken=nextToken
                )
                results.extend(response['CoveragesByTime'])
                if 'nextToken' in response:
                    nextToken = response['nextToken']
                else:
                    nextToken = False
            
            # Transform API response into rows with date and coverage percentage
            rows = []
            for v in results:
                row = {'date':v['TimePeriod']['Start']}
                row.update({'Coverage%':float(v['Total']['CoverageHours']['CoverageHoursPercentage'])})
                rows.append(row)  
                    
            df = pd.DataFrame(rows)
            df.set_index("date", inplace= True)
            df = df.fillna(0.0)
            df = df.T

        # --- RIUtilization / RIUtilizationSavings: 6-month RI usage metrics ---
        elif Name in ['RIUtilization','RIUtilizationSavings']:
            #Only Six month to support savings
            results = []
            response = self.client.get_reservation_utilization(
                TimePeriod={
                    'Start': self.sixmonth.isoformat(),
                    'End': self.riend.isoformat()
                },
                Granularity='MONTHLY'
            )
            results.extend(response['UtilizationsByTime'])
            # Handle pagination for utilization data
            while 'nextToken' in response:
                nextToken = response['nextToken']
                response = self.client.get_reservation_utilization(
                    TimePeriod={
                        'Start': self.sixmonth.isoformat(),
                        'End': self.riend.isoformat()
                    },
                    Granularity='MONTHLY',
                    NextPageToken=nextToken
                )
                results.extend(response['UtilizationsByTime'])
                if 'nextToken' in response:
                    nextToken = response['nextToken']
                else:
                    nextToken = False
            
            rows = []
            if results:
                # Build rows with either savings dollars or utilization percentage
                for v in results:
                    row = {'date':v['TimePeriod']['Start']}
                    if Savings:
                        row.update({'Savings$':float(v['Total']['NetRISavings'])})
                    else:
                        row.update({'Utilization%':float(v['Total']['UtilizationPercentage'])})
                    rows.append(row)  
                        
                df = pd.DataFrame(rows)
                df.set_index("date", inplace= True)
                df = df.fillna(0.0)
                df = df.T
                type = 'chart'
            else:
                # No RI utilization data available - output empty table
                df = pd.DataFrame(rows)
                type = 'table' #Dont try chart empty result

        # --- RIRecommendation: Purchase recommendations based on 60-day usage ---
        elif Name == 'RIRecommendation':
            results = []
            response = self.client.get_reservation_purchase_recommendation(
                #AccountId='string', May use for Linked view
                LookbackPeriodInDays='SIXTY_DAYS',
                TermInYears='ONE_YEAR',
                PaymentOption=PaymentOption,
                Service=Service
            )
            results.extend(response['Recommendations'])
            # Handle pagination for recommendations
            while 'nextToken' in response:
                nextToken = response['nextToken']
                response = self.client.get_reservation_purchase_recommendation(
                    #AccountId='string', May use for Linked view
                    LookbackPeriodInDays='SIXTY_DAYS',
                    TermInYears='ONE_YEAR',
                    PaymentOption=PaymentOption,
                    Service=Service,
                    NextPageToken=nextToken
                )
                results.extend(response['Recommendations'])
                if 'nextToken' in response:
                    nextToken = response['nextToken']
                else:
                    nextToken = False
                
            # Flatten nested recommendation details into flat rows for the DataFrame.
            # Each recommendation contains instance details specific to the service
            # (e.g., EC2InstanceDetails, RDSInstanceDetails), so we dynamically
            # pick the first key from InstanceDetails to get the right detail type.
            rows = []
            for i in results:
                for v in i['RecommendationDetails']:
                    row = v['InstanceDetails'][list(v['InstanceDetails'].keys())[0]]
                    row['Recommended']=v['RecommendedNumberOfInstancesToPurchase']
                    row['Minimum']=v['MinimumNumberOfInstancesUsedPerHour']
                    row['Maximum']=v['MaximumNumberOfInstancesUsedPerHour']
                    row['Savings']=v['EstimatedMonthlySavingsAmount']
                    row['OnDemand']=v['EstimatedMonthlyOnDemandCost']
                    row['BreakEvenIn']=v['EstimatedBreakEvenInMonths']
                    row['UpfrontCost']=v['UpfrontCost']
                    row['MonthlyCost']=v['RecurringStandardMonthlyCost']
                    rows.append(row)  
                
                    
            df = pd.DataFrame(rows)
            df = df.fillna(0.0)
            type = 'table' #Dont try chart this - tabular data is more useful for recommendations
        self.reports.append({'Name':Name,'Data':df, 'Type':type})
            
    def addLinkedReports(self, Name='RI_{}',PaymentOption='PARTIAL_UPFRONT'):
        """Placeholder for future per-account linked RI reports.

        This method is not yet implemented. It is intended to generate
        Reserved Instance reports broken down by individual linked accounts
        in an AWS Organization.
        """
        pass
            
    def addReport(self, Name="Default",GroupBy=[{"Type": "DIMENSION","Key": "SERVICE"},], 
    Style='Total', NoCredits=True, CreditsOnly=False, RefundOnly=False, UpfrontOnly=False, IncSupport=False, IncTax=True):
        """Query Cost Explorer API and add a cost report to the report queue.

        This is the primary report generation method. It queries the AWS Cost Explorer
        GetCostAndUsage API with specified filters and groupings, transforms the
        response into a pandas DataFrame (rows=categories, columns=months), and
        appends the result to self.reports.

        The method supports flexible filtering to isolate specific cost types
        (credits only, refunds only, etc.) and can group costs by any supported
        dimension (SERVICE, LINKED_ACCOUNT, REGION) or by Cost Allocation Tags.

        Args:
            Name (str): Report name, used as the Excel sheet/tab name.
            GroupBy (list): List of grouping dicts for the API. Each dict has:
                - "Type": "DIMENSION" or "TAG"
                - "Key": The dimension/tag key (e.g., "SERVICE", "LINKED_ACCOUNT")
                Pass an empty list [] for ungrouped totals.
            Style (str): How to present the data:
                - 'Total': Raw cost values per month.
                - 'Change': Month-over-month difference (current minus previous).
            NoCredits (bool): If True (default), exclude credits, refunds, upfront
                RI fees, and support from the results via a NOT filter.
            CreditsOnly (bool): If True, show ONLY credit line items.
            RefundOnly (bool): If True, show ONLY refund line items.
            UpfrontOnly (bool): If True, show ONLY upfront RI fee line items.
            IncSupport (bool): If True, include support charges even when NoCredits
                is True. Overridden by the global INC_SUPPORT setting.
            IncTax (bool): If True (default), include tax. If False, tax is added
                to the exclusion filter.

        Returns:
            None. Appends a report dict to self.reports with keys:
                'Name' (str), 'Data' (DataFrame), 'Type' (str, always 'chart').
        """
        type = 'chart' #other option table
        results = []

        # If NoCredits is False, make a simple query with no filter at all.
        # This gives the raw, unfiltered cost data including everything.
        if not NoCredits:
            response = self.client.get_cost_and_usage(
                TimePeriod={
                    'Start': self.start.isoformat(),
                    'End': self.end.isoformat()
                },
                Granularity='MONTHLY',
                Metrics=[
                    'UnblendedCost',
                ],
                GroupBy=GroupBy
            )
        else:
            # --- Build the Filter object ---
            # The filter excludes specific RECORD_TYPE values from results.
            # We use an "And" compound filter so we can combine dimension filters
            # with optional tag filters.
            Filter = {"And": []}

            # Default exclusion: Credits, Refunds, Upfront RI fees, and Support.
            # This gives a "clean" view of actual operational spending.
            Dimensions={"Not": {"Dimensions": {"Key": "RECORD_TYPE","Values": ["Credit", "Refund", "Upfront", "Support"]}}}

            # If support should be included (global or per-report), remove it from exclusions
            if INC_SUPPORT or IncSupport: #If global set for including support, we dont exclude it
                Dimensions={"Not": {"Dimensions": {"Key": "RECORD_TYPE","Values": ["Credit", "Refund", "Upfront"]}}}

            # Override: show ONLY credits (useful for seeing credit impact)
            if CreditsOnly:
                Dimensions={"Dimensions": {"Key": "RECORD_TYPE","Values": ["Credit",]}}

            # Override: show ONLY refunds
            if RefundOnly:
                Dimensions={"Dimensions": {"Key": "RECORD_TYPE","Values": ["Refund",]}}

            # Override: show ONLY upfront RI fees
            if UpfrontOnly:
                Dimensions={"Dimensions": {"Key": "RECORD_TYPE","Values": ["Upfront",]}}

            # If we are using a NOT filter and tax should be excluded,
            # append "Tax" to the list of excluded record types
            if "Not" in Dimensions and (not INC_TAX or not IncTax): #If filtering Record_Types and Tax excluded
                Dimensions["Not"]["Dimensions"]["Values"].append("Tax")

            # --- Optional TAG_KEY filtering ---
            # If TAG_KEY is set globally, look up matching tag values and add
            # a tag-based filter so only tagged resources are included in results.
            tagValues = None
            if TAG_KEY:
                tagValues = self.client.get_tags(
                    SearchString=TAG_VALUE_FILTER,
                    TimePeriod = {
                        'Start': self.start.isoformat(),
                        'End': datetime.date.today().isoformat()
                    },
                    TagKey=TAG_KEY
                )

            # Combine dimension filter with tag filter using "And" if both exist.
            # If no tag filter, just use the dimension filter directly.
            if tagValues:
                Filter["And"].append(Dimensions)
                if len(tagValues["Tags"]) > 0:
                    Tags = {"Tags": {"Key": TAG_KEY, "Values": tagValues["Tags"]}}
                    Filter["And"].append(Tags)
            else:
                Filter = Dimensions.copy()

            response = self.client.get_cost_and_usage(
                TimePeriod={
                    'Start': self.start.isoformat(),
                    'End': self.end.isoformat()
                },
                Granularity='MONTHLY',
                Metrics=[
                    'UnblendedCost',
                ],
                GroupBy=GroupBy,
                Filter=Filter
            )

        if response:
            results.extend(response['ResultsByTime'])
     
            # Handle pagination - Cost Explorer API may split results across pages
            while 'nextToken' in response:
                nextToken = response['nextToken']
                response = self.client.get_cost_and_usage(
                    TimePeriod={
                        'Start': self.start.isoformat(),
                        'End': self.end.isoformat()
                    },
                    Granularity='MONTHLY',
                    Metrics=[
                        'UnblendedCost',
                    ],
                    GroupBy=GroupBy,
                    NextPageToken=nextToken
                )
     
                results.extend(response['ResultsByTime'])
                if 'nextToken' in response:
                    nextToken = response['nextToken']
                else:
                    nextToken = False

        # --- Transform API results into a pandas DataFrame ---
        # Each time period becomes a row, with columns for each group (service,
        # account, region, or tag value). Account IDs are replaced with friendly
        # names from self.accounts using the ACCOUNT_LABEL field.
        rows = []
        sort = ''
        for v in results:
            row = {'date':v['TimePeriod']['Start']}
            sort = v['TimePeriod']['Start']
            for i in v['Groups']:
                key = i['Keys'][0]
                # Replace raw account ID with human-readable label (Email/Name)
                if key in self.accounts:
                    key = self.accounts[key][ACCOUNT_LABEL]
                row.update({key:float(i['Metrics']['UnblendedCost']['Amount'])}) 
            if not v['Groups']:
                row.update({'Total':float(v['Total']['UnblendedCost']['Amount'])})
            rows.append(row)  

        df = pd.DataFrame(rows)
        df.set_index("date", inplace= True)
        df = df.fillna(0.0)
        
        # Style='Change': Calculate month-over-month differences.
        # For each month, subtract the previous month's value to show the delta.
        # This highlights spending increases/decreases rather than absolute values.
        if Style == 'Change':
            dfc = df.copy()
            lastindex = None
            for index, row in df.iterrows():
                if lastindex:
                    for i in row.index:
                        try:
                            df.at[index,i] = dfc.at[index,i] - dfc.at[lastindex,i]
                        except:
                            logging.exception("Error")
                            df.at[index,i] = 0
                lastindex = index

        # Transpose so rows=categories (services/accounts) and columns=months,
        # then sort by the most recent month's value (descending) for readability.
        df = df.T
        df = df.sort_values(sort, ascending=False)
        self.reports.append({'Name':Name,'Data':df, 'Type':type})
        
        
    def generateExcel(self):
        """Generate the final Excel workbook with charts and deliver it.

        Iterates over all queued reports in self.reports, writes each as a separate
        Excel sheet with data and (for chart-type reports) a stacked column chart.
        The workbook is saved to /tmp/ (Lambda's writable filesystem), then
        optionally uploaded to S3 and/or emailed via SES.

        The generated Excel file contains:
            - One sheet per report, named by report['Name']
            - Raw data in columns A onward (categories in column A, months in row 1)
            - For 'chart' type reports: a stacked column chart inserted at cell O2,
              scaled 2x in both dimensions for readability

        Delivery:
            - S3: If S3_BUCKET env var is set, uploads the file to that bucket
            - Email: If SES_SEND env var is set, sends the file as an attachment
              to the comma-separated list of recipients

        Returns:
            None. Side effects: writes file to /tmp, uploads to S3, sends email.
        """
        # Create a Pandas Excel writer using XlsxWriter as the engine.\
        os.chdir('/tmp')
        writer = pd.ExcelWriter('cost_explorer_report.xlsx', engine='xlsxwriter')
        workbook = writer.book
        for report in self.reports:
            print(report['Name'],report['Type'])
            report['Data'].to_excel(writer, sheet_name=report['Name'])
            worksheet = writer.sheets[report['Name']]
            if report['Type'] == 'chart':
                
                # Create a stacked column chart for visual cost breakdown.
                # Each row in the DataFrame becomes a data series in the chart.
                chart = workbook.add_chart({'type': 'column', 'subtype': 'stacked'})
                
                # chartend controls how many months of data to include in the chart.
                # Default 12 months; if CURRENT_MONTH is enabled, include 13 columns
                # to account for the partial current month.
                chartend=12
                if CURRENT_MONTH:
                    chartend=13

                # Add one series per category (row in the transposed DataFrame).
                # Each series references a row of data and uses the month headers
                # as category (x-axis) labels.
                for row_num in range(1, len(report['Data']) + 1):
                    chart.add_series({
                        'name':       [report['Name'], row_num, 0],
                        'categories': [report['Name'], 0, 1, 0, chartend],
                        'values':     [report['Name'], row_num, 1, row_num, chartend],
                    })
                chart.set_y_axis({'label_position': 'low'})
                chart.set_x_axis({'label_position': 'low'})
                # Insert chart at column O, row 2, with 2x scaling for readability
                worksheet.insert_chart('O2', chart, {'x_scale': 2.0, 'y_scale': 2.0})
        writer.save()
        
        # --- S3 Upload ---
        # Upload the generated Excel report to the configured S3 bucket.
        # The file is stored at the root of the bucket with a fixed name.
        if os.environ.get('S3_BUCKET'):
            s3 = boto3.client('s3')
            s3.upload_file("cost_explorer_report.xlsx", os.environ.get('S3_BUCKET'), "cost_explorer_report.xlsx")

        # --- Email via SES ---
        # Construct a multipart MIME email with the Excel file as an attachment
        # and send it to the configured recipient list.
        if os.environ.get('SES_SEND'):
            #Email logic
            msg = MIMEMultipart()
            msg['From'] = os.environ.get('SES_FROM')
            msg['To'] = COMMASPACE.join(os.environ.get('SES_SEND').split(","))
            msg['Date'] = formatdate(localtime=True)
            msg['Subject'] = "Cost Explorer Report"
            text = "Find your Cost Explorer report attached\n\n"
            msg.attach(MIMEText(text))
            with open("cost_explorer_report.xlsx", "rb") as fil:
                part = MIMEApplication(
                    fil.read(),
                    Name="cost_explorer_report.xlsx"
                )
            part['Content-Disposition'] = 'attachment; filename="%s"' % "cost_explorer_report.xlsx"
            msg.attach(part)
            #SES Sending - use the configured SES_REGION for the SES client
            ses = boto3.client('ses', region_name=SES_REGION)
            result = ses.send_raw_email(
                Source=msg['From'],
                Destinations=os.environ.get('SES_SEND').split(","),
                RawMessage={'Data': msg.as_string()}
            )     


def main_handler(event=None, context=None):
    """AWS Lambda entry point for the Cost Explorer report generator.

    This function orchestrates the full report generation workflow:
    1. Creates a CostExplorer instance (sets up date ranges, fetches accounts)
    2. Adds billing summary reports (total, changes, credits, refunds, RI upfront)
    3. Adds breakdown reports grouped by service, account, and region
    4. Adds Cost Allocation Tag reports (if COST_TAGS env var is configured)
    5. Adds Reserved Instance reports (coverage, utilization, recommendations)
    6. Generates the Excel output and delivers via S3/SES

    Args:
        event: Lambda event object (from CloudWatch Events or manual invoke).
            Not used - the function behavior is driven entirely by env vars.
        context: Lambda context object (provides runtime info like timeout).
            Not used in this function.

    Returns:
        str: "Report Generated" on success.
    """
    costexplorer = CostExplorer(CurrentMonth=False)

    # --- Overall Billing Summary Reports ---
    # These use an empty GroupBy to show aggregate totals across the whole account.
    #Default addReport has filter to remove Support / Credits / Refunds / UpfrontRI / Tax
    costexplorer.addReport(Name="Total", GroupBy=[],Style='Total',IncSupport=True)
    costexplorer.addReport(Name="TotalChange", GroupBy=[],Style='Change')
    costexplorer.addReport(Name="TotalInclCredits", GroupBy=[],Style='Total',NoCredits=False,IncSupport=True)
    costexplorer.addReport(Name="TotalInclCreditsChange", GroupBy=[],Style='Change',NoCredits=False)
    costexplorer.addReport(Name="Credits", GroupBy=[],Style='Total',CreditsOnly=True)
    costexplorer.addReport(Name="Refunds", GroupBy=[],Style='Total',RefundOnly=True)
    costexplorer.addReport(Name="RIUpfront", GroupBy=[],Style='Total',UpfrontOnly=True)

    # --- Breakdown Reports ---
    # Group costs by different dimensions to show where money is being spent.
    costexplorer.addReport(Name="Services", GroupBy=[{"Type": "DIMENSION","Key": "SERVICE"}],Style='Total',IncSupport=True)
    costexplorer.addReport(Name="ServicesChange", GroupBy=[{"Type": "DIMENSION","Key": "SERVICE"}],Style='Change')
    costexplorer.addReport(Name="Accounts", GroupBy=[{"Type": "DIMENSION","Key": "LINKED_ACCOUNT"}],Style='Total')
    costexplorer.addReport(Name="AccountsChange", GroupBy=[{"Type": "DIMENSION","Key": "LINKED_ACCOUNT"}],Style='Change')
    costexplorer.addReport(Name="Regions", GroupBy=[{"Type": "DIMENSION","Key": "REGION"}],Style='Total')
    costexplorer.addReport(Name="RegionsChange", GroupBy=[{"Type": "DIMENSION","Key": "REGION"}],Style='Change')

    # --- Cost Allocation Tag Reports ---
    # If COST_TAGS env var is set (comma-separated tag keys), generate a Total
    # and Change report for each tag. Tab names are truncated to 31 chars (Excel limit).
    if os.environ.get('COST_TAGS'): #Support for multiple/different Cost Allocation tags
        for tagkey in os.environ.get('COST_TAGS').split(','):
            tabname = tagkey.replace(":",".") #Remove special chars from Excel tabname
            costexplorer.addReport(Name="{}".format(tabname)[:31], GroupBy=[{"Type": "TAG","Key": tagkey}],Style='Total')
            costexplorer.addReport(Name="Change-{}".format(tabname)[:31], GroupBy=[{"Type": "TAG","Key": tagkey}],Style='Change')

    # --- Reserved Instance (RI) Reports ---
    # These may fail if the account has no RI usage, so wrapped in try/except.
    try:
        costexplorer.addRiReport(Name="RICoverage")
        costexplorer.addRiReport(Name="RIUtilization")
        costexplorer.addRiReport(Name="RIUtilizationSavings", Savings=True)
        costexplorer.addRiReport(Name="RIRecommendation") #Service supported value(s): Amazon Elastic Compute Cloud - Compute, Amazon Relational Database Service
    except Exception:
        pass #Don't fail if account doesnt have any RI use
    costexplorer.generateExcel()
    return "Report Generated"

if __name__ == '__main__':
    main_handler()
