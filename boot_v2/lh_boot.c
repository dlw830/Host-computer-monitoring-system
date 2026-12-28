#include "lh_boot.h"
#include <string.h>
static uint32_t u(const uint8_t *p){
    return p[0]|((uint32_t)p[1]<<8)|((uint32_t)p[2]<<16)|((uint32_t)p[3]<<24);
}
static void put(uint8_t *p,uint32_t x){
    for(int i=0;i<4;i++) p[i]=(uint8_t)(x>>(8*i));
}
static uint16_t crc(const uint8_t *p,size_t n){
    uint16_t c=65535;
    while(n--){
        c^=(uint16_t)*p++<<8;
        for(int j=0;j<8;j++) c=(uint16_t)((c<<1)^((c&32768)?0x1021:0));
    }
    return c;
}
static int accepts(const lh_target *t,const uint8_t *h){
    uint32_t n=u(h+56);
    return t->flags==1 && t->uid && t->product && t->partition && t->alignment && t->write
        && t->capacity && t->base<=UINT32_MAX-(t->capacity-1)
        && !memcmp(h,"LHFW",4) && u(h+4)==65536 && !u(h+64)
        && t->product==u(h+8) && t->hw>=u(h+12) && t->hw<=u(h+16)
        && t->boot>=u(h+20) && t->version<=u(h+24) && t->arch==u(h+28)
        && t->partition==u(h+32) && t->base==u(h+36) && t->capacity==u(h+40)
        && t->alignment==u(h+44) && n && n<=t->capacity && !(n%t->alignment)
        && !(n%t->write) && t->policy && t->policy(h);
}
size_t lh_exchange(lh_boot *b,const uint8_t *r,size_t n,uint8_t tx[125]){
    lh_target *t=&b->t;
    if(n<9 || n>1033 || r[0]!=165 || r[1]!=90 || r[2]!=t->address || r[2]==255
       || n!=9u+r[5]+256u*r[6] || crc(r+2,n-4)!=r[n-2]+256u*r[n-1]) return 0;
    unsigned cmd=r[3],len=(unsigned)n-9,status=0,extra=0;
    const uint8_t *p=r+7;
    uint8_t *e=tx+15;
    uint32_t size=u(b->header+56);
    if(cmd==112 || (cmd&128)) return 0;
    if(cmd>=1 && cmd<=3){
        if(len) return 0;
        if(cmd==3){
            const uint32_t fields[]={t->product,t->hw,t->boot,t->version,t->arch,t->partition,
                t->base,t->capacity,t->alignment,t->write,t->chunk,t->payload,
                t->erase_ms,t->write_ms,t->verify_ms,t->uid,t->flags,t->length};
            put(e,0x00688001);
            for(int i=0;i<18;i++) put(e+4+4*i,fields[i]);
            memcpy(e+76,t->digest,32);
            extra=108;
        }else{
            put(e,0x00020200);
            e[4]=(uint8_t)t->chunk; e[5]=(uint8_t)(t->chunk>>8);
            put(e+6,t->base); put(e+10,t->capacity);
            put(e+14,t->length?0xfffffffc:(b->state==1?0xfffffffe:0xffffffff));
            put(e+18,t->page); extra=22;
        }
    }else{
        if(len<8 || len>t->payload) return 0;
        memcpy(e,p,8); extra=8;
        if(cmd==7){
            if(len!=112 || u(p+8)!=t->uid || !accepts(t,p+12)) status=7;
            else if(b->state==1 || (b->state==2 && !memcmp(b->sid,p,8))) status=4;
            else{
                memcpy(b->sid,p,8); memcpy(b->header,p+12,100);
                b->prepared=1; b->offset=0; b->state=0;
                b->next_seq=(uint8_t)(r[4]+1);
            }
        }else if(memcmp(b->sid,p,8) || (!b->prepared && b->state!=2)) status=4;
        else if(cmd!=17 && len!=8) status=2;
        else if(cmd==19){
            if(b->state!=2){ b->state=0; b->prepared=0; b->offset=0; }
        }else if(cmd==20){
            if(b->state==2 && t->length) b->reset_after_tc=1;
            else status=4;
        }else if(cmd==18 && b->state==2 && (uint8_t)(r[4]+1)==b->next_seq){
            /* Duplicate END, already committed. */
        }else if(cmd==16 && b->state==1 && !b->offset && (uint8_t)(r[4]+1)==b->next_seq){
            /* Duplicate BEGIN. */
        }else if(cmd==17 && b->state==1 && len>12 && (uint8_t)(r[4]+1)==b->next_seq
                 && len-12<=b->offset && u(p+8)==b->offset-(len-12)){
            if(!t->same || !t->same(u(p+8),p+12,len-12)) status=6;
        }else if(r[4]!=b->next_seq) status=5;
        else if(cmd==16 && b->prepared && b->state==0){
            if(!accepts(t,b->header) || !t->begin || !t->store || !t->commit) status=7;
            else{
                t->length=0; memset(t->digest,0,32);
                if(!t->begin(size)) status=8;
                else b->state=1;
            }
        }else if(cmd==17 && b->state==1 && len>12){
            unsigned k=len-12;
            if(k>t->chunk || k%t->write || k%t->alignment || u(p+8)!=b->offset
                || b->offset>size || k>size-b->offset) status=6;
            else if(!t->store(b->offset,p+12,k)) status=8;
            else b->offset+=k;
        }else if(cmd==18 && b->state==1 && b->offset==size){
            if(!t->commit(b->header)) status=9;
            else{
                t->length=size; t->version=u(b->header+24);
                memcpy(t->digest,b->header+68,32); b->state=2; b->prepared=0;
            }
        }else status=4;
        if(!status && cmd>=16 && cmd<=18) b->next_seq=(uint8_t)(r[4]+1);
        if(status==8 || status==9){ b->prepared=0; b->state=0; }
    }
    memcpy(tx,r,5); tx[3]|=128; tx[5]=(uint8_t)(8+extra); tx[6]=0;
    tx[7]=(uint8_t)status; tx[8]=(uint8_t)cmd; tx[9]=status?b->next_seq:(uint8_t)(r[4]+1);
    tx[10]=b->state; put(tx+11,b->offset);
    uint16_t c=crc(tx+2,13+extra);
    tx[15+extra]=(uint8_t)c; tx[16+extra]=(uint8_t)(c>>8);
    return 17+extra;
}
