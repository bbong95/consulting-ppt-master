"""Adapter for apex57_assets.py, explicitly enabled with per-run consent.
Use only with user-authorized, non-confidential prompts and a configured API key.
"""
import argparse,sys
from apex56_integrity import load
from apex58_provider import generation
if __name__=='__main__':
 a=argparse.ArgumentParser();a.add_argument('--request',required=True);a.add_argument('--out',required=True);x=a.parse_args();j=load(x.request)
 try:
  if j.get('external_api_consent') is not True:raise ValueError('job must include explicit external_api_consent after operator approval')
  generation(j,x.out,True)
 except Exception as e:print('BLOCKED: '+str(e));sys.exit(2)
