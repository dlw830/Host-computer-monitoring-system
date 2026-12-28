/* Desktop test fixture only. Never link into device firmware. */
#include "lh_boot.h"
#include <string.h>
static lh_boot b;
static unsigned char flash[65536];
static unsigned char expected[65536];
static unsigned erases,writes,commits;
static int ok(const uint8_t *h){ return h[0]=='L'; }
static int begin(uint32_t n){ ++erases; memset(flash,255,n); return 1; }
static int same(uint32_t off,const uint8_t *p,uint32_t n){ return !memcmp(flash+off,p,n); }
static int store(uint32_t off,const uint8_t *p,uint32_t n){
    ++writes; memcpy(flash+off,p,n); return same(off,p,n);
}
static int commit(const uint8_t *h){
    (void)h; ++commits; return !memcmp(flash,expected,sizeof flash);
}
#ifdef _WIN32
#define API __declspec(dllexport)
#else
#define API
#endif
API void init(const uint8_t *data,unsigned n,unsigned arch,unsigned chunk){
    memset(&b,0,sizeof b); memset(expected,255,sizeof expected); memset(flash,255,sizeof flash);
    if(n<=sizeof expected) memcpy(expected,data,n);
    erases=writes=commits=0;
    b.t=(lh_target){42,2,2,0,arch,1,0x08004000,65536,4,4,chunk,1024,
                     100,50,100,789,1,0,{0},512,1,ok,begin,store,same,commit};
}
API unsigned exchange(const uint8_t *r,unsigned n,uint8_t *tx){ return (unsigned)lh_exchange(&b,r,n,tx); }
API unsigned count(unsigned i){ return i==0?erases:i==1?writes:commits; }
